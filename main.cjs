'use strict';

const { app, BrowserWindow, dialog, ipcMain, safeStorage } = require('electron');
const path = require('node:path');
const { pathToFileURL } = require('node:url');
const { atomicWrite, createStore, windowsKey } = require('./lib/funds-store.cjs');
const { maxBytes, exportBundle, importBundle } = require('./lib/funds-transfer.cjs');

app.setName('款路资金分析');
const index = path.join(__dirname, 'index.html');
const indexUrl = pathToFileURL(index).href;
let mainWindow;
let store;
let ocr;

function request(channel, callback) {
  ipcMain.handle(channel, async (event, ...args) => {
    if (event.sender !== mainWindow?.webContents || event.senderFrame?.url !== indexUrl ||
        event.senderFrame !== event.sender.mainFrame) return { ok: false, error: '无效的窗口请求。' };
    try { return await callback(...args); }
    catch (error) { return { ok: false, error: error.message || String(error) }; }
  });
}

const extensions = { xlsx: 'Excel 工作簿', png: 'PNG 图片', svg: 'SVG 图像', pdf: 'PDF 文件', docx: 'Word 文档' };

async function saveAs(buffer, filename, extension) {
  if (!Object.hasOwn(extensions, extension)) throw new Error('不支持该导出格式。');
  if (buffer.length > maxBytes) throw new Error('导出文件超出大小上限。');
  const name = String(filename || '资金分析').split(/[\\/]/).pop().replace(/[<>:"|?*\x00-\x1f]/g, '');
  const defaultPath = name.toLowerCase().endsWith('.' + extension) ? name : name + '.' + extension;
  const result = await dialog.showSaveDialog(mainWindow, {
    title: '保存文件', defaultPath, filters: [{ name: extensions[extension], extensions: [extension] }]
  });
  if (result.canceled || !result.filePath) return { ok: false, canceled: true };
  await atomicWrite(result.filePath, buffer);
  return { ok: true };
}

async function printPdf(html) {
  if (typeof html !== 'string' || html.length > 16 * 1024 * 1024) throw new Error('PDF 内容超过大小上限。');
  const preview = new BrowserWindow({ show: false, webPreferences: {
    sandbox: true, contextIsolation: true, nodeIntegration: false, javascript: false
  } });
  preview.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  const policy = '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; style-src \'unsafe-inline\'; img-src data:">';
  try {
    await preview.loadURL('data:text/html;charset=utf-8,' + encodeURIComponent(policy + html));
    return await preview.webContents.printToPDF({ printBackground: true, preferCSSPageSize: true, pageSize: 'A4' });
  } finally { preview.destroy(); }
}

function loadOcr() {
  if (!ocr) {
    ocr = Promise.resolve().then(async () => {
      const ort = require('onnxruntime-node');
      const engine = require('./lib/ocr-engine.js').createEngine(ort, path.join(__dirname, 'vendor', 'ppocr'));
      await engine.warmup();
      return engine;
    }).catch(error => { ocr = null; throw error; });
  }
  return ocr;
}

function register() {
  request('kuanlu:load', async () => ({ ok: true, records: await store.load() }));
  request('kuanlu:save', async records => { await store.save(records); return { ok: true }; });
  request('kuanlu:save-blob', (data, name, ext) => {
    if (typeof data !== 'string' || data.length > Math.ceil(maxBytes * 4 / 3) + 4) throw new Error('无法导出该文件。');
    return saveAs(Buffer.from(data, 'base64'), name, ext);
  });
  request('kuanlu:word', (model, name) => {
    if (!model || typeof model !== 'object') throw new Error('无效的 Word 报告。');
    const images = (Array.isArray(model.images) ? model.images : []).map(image => {
      const match = image && typeof image.src === 'string' && /^data:image\/(?:png|jpeg);base64,([a-z0-9+/=]+)$/i.exec(image.src);
      return match && typeof image.name === 'string' && match[1].length <= 20 * 1024 * 1024 ?
        { name: image.name, data: Buffer.from(match[1], 'base64') } : null;
    }).filter(Boolean);
    return saveAs(require('./lib/docx.js').build({ ...model, images }), name, 'docx');
  });
  request('kuanlu:pdf', async (html, name) => saveAs(await printPdf(html), name, 'pdf'));
  request('kuanlu:ocr', async input => {
    const { w, h, data } = input || {};
    if (!Number.isInteger(w) || !Number.isInteger(h) || w < 1 || h < 1 || w * h > 25000000 ||
        !(data instanceof ArrayBuffer) || data.byteLength !== w * h * 4) throw new Error('图片尺寸或像素数据无效。');
    const result = await (await loadOcr()).recognize({ w, h, rgba: new Uint8Array(data) });
    const lines = result.lines;
    return { ok: true, lines, text: lines.map(line => line.text).join('\n'),
      confidence: lines.length ? Math.round(lines.reduce((sum, line) => sum + (line.confidence || 0), 0) / lines.length) : 0,
      engine: 'onnx', deskewDeg: result.deskewDeg, cells: result.cells, loadMs: result.loadMs };
  });
  request('kuanlu:ocr-warmup', async () => { await loadOcr(); return { ok: true }; });
  request('kuanlu:import', async (data, password) => {
    if (!(data instanceof ArrayBuffer) || data.byteLength > maxBytes + 128) throw new Error('迁移包超过大小上限。');
    return { ok: true, ...await store.import(await importBundle(Buffer.from(data), password)) };
  });
  request('kuanlu:backup', async password => {
    const records = await store.load();
    if (!records.length) throw new Error('当前没有资金分析记录。');
    const data = await exportBundle(records, password);
    const result = await dialog.showSaveDialog(mainWindow, {
      title: '保存加密资金备份', defaultPath: '款路资金分析.kuanlu', filters: [{ name: '款路迁移包', extensions: ['kuanlu'] }]
    });
    if (result.canceled || !result.filePath) return { ok: false, canceled: true };
    await atomicWrite(result.filePath, data);
    return { ok: true, count: records.length };
  });
}

function start() {
  const session = app.getPath('userData');
  store = createStore(session, safeStorage, process.platform === 'win32' ? windowsKey : null);
  register();
  mainWindow = new BrowserWindow({
    title: '款路资金分析', width: 1440, height: 950, minWidth: 800, minHeight: 560, autoHideMenuBar: true,
    backgroundColor: '#f3f6f6', webPreferences: {
      preload: path.join(__dirname, 'preload.cjs'), sandbox: true, contextIsolation: true, nodeIntegration: false
    }
  });
  mainWindow.webContents.setWindowOpenHandler(() => ({ action: 'deny' }));
  mainWindow.webContents.on('will-navigate', (event, url) => {
    if (url !== indexUrl) event.preventDefault();
  });
  mainWindow.webContents.session.setPermissionRequestHandler((_wc, _permission, callback) => callback(false));
  return mainWindow.loadFile(index);
}

if (!app.requestSingleInstanceLock()) app.quit();
else {
  app.on('second-instance', () => {
    if (mainWindow?.isMinimized()) mainWindow.restore();
    mainWindow?.focus();
  });
  app.whenReady().then(start).catch(error => {
    dialog.showErrorBox('款路资金分析启动失败', error.message);
    app.exit(1);
  });
  app.on('window-all-closed', () => app.quit());
}
