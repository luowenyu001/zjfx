/* bzl-ocr.js -- 本地离线 OCR（R95 建，2026-12-07 换引擎为 RapidOCR/ONNX）。
 * 引擎：PP-OCRv6 det + PP-OCRv4 mobile cls + PP-OCRv6 rec small，经主进程
 * onnxruntime-node 1.18.0 跑（lib/ocr-engine.js，模型 vendor/ppocr/，原生模块
 * 在 app.asar.unpacked/node_modules/onnxruntime-node；接线仿 STT 的主进程
 * + IPC 桥：electron-main.js 的 bilu:ocr-recognize / bilu:ocr-prewarm，
 * electron-preload.js 的 biluDesktop.ocrRecognize / ocrPrewarm）。
 * 渲染器只做：图片解码（canvas，PNG/JPEG/EXIF 均可）→ 发 RGBA 像素给主进程
 * → 收合并后的行文本。引擎细节（det/cls/rec/行合并）全在 ocr-engine.js，
 * 以后再换引擎只改那一处 + 主进程 handler，渲染器接口不动。
 * 行合并：det 按格子出框，银行流水先是一格一格的“单元格行”；ocr-engine.js
 * 的 groupRows 按纠偏后的行聚类拼回整行（日期+金额同一行），资金分析
 * parseOcrBillLines 才能按行解析；倾斜 1.5 度表的行序也由它纠正（bk02）。
 * cls 注意：方向分类模型输出本身已是 softmax 概率，取 argmax + 原值，
 * 绝不许再套一层 softmax（否则 score 恒 <=0.731，永远达不到 0.9 旋转阈值，
 * 倒置照片认错；见 OCR-ONNX-ELECTRON22-20261207.md §4.2）。
 * 5 个入口：
 *  ① 证件（main.html 三处“识别证件”）：身份证/驾驶证 → 字段确认后填入
 *  ② 票据（bzl-zijin.js 导入面板）：解析行 → 复用现有导入链路
 *  ③ 接受证据（bzl-zhengju.js）：图片文字 → note
 *  ④ 提取（bzl-extract.js）：截图文字 → process + 附录行
 *  ⑤ 编辑器截图识别（工具栏 btnOcrShot）：文件选择或剪贴板粘贴 → 光标处插入
 * 截屏区域捕捉（desktopCapturer + 遮罩）是 phase 2，本轮不做。
 * 剪贴板读取走 paste 事件（bzl-photo.js:922 前例）：Electron 渲染器
 * 没有 clipboard.readImage()（那是主进程 API），navigator.clipboard.read()
 * 又要主进程放权限；paste 事件免权限，用户 Win+Shift+S 后 Ctrl+V 即可。
 * 铁律：确认框复用 #appDlg（绝不用 window.confirm）；填充走原生
 * setter + input/change 事件（jjSetInputVal 写法），走自动保存链路、
 * 无弹窗；绝不覆盖已手填的值（确认框新旧并列、默认只填空字段）；
 * 身份证号/金额/卡号须在确认框里逐字核对（标题写明）。
 * 文件选择 input.click() 只用来打开系统选文件框，不是导航模拟点击。
 */
(function () {
  'use strict';

  /* ---------- 小工具（与 bzl-law.js 同款） ---------- */
  function $(id) { return document.getElementById(id); }
  function el(tag, cls, text) {
    var e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text != null) e.textContent = text;
    return e;
  }
  function escHtml(s) {
    return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function toast(msg) {
    try {
      if (typeof window.__bzlShowToast === 'function') { window.__bzlShowToast(msg); return; }
    } catch (e) {}
    try {
      var t = document.createElement('div');
      t.className = 'bzl-case-toast';
      t.textContent = msg;
      document.body.appendChild(t);
      setTimeout(function () { if (t.parentNode) t.parentNode.removeChild(t); }, 2200);
    } catch (e) {}
  }

  /* ---------- 引擎（主进程 ONNX，渲染器只发像素） ---------- */
  var _ready = false;
  var _lastMs = 0;
  var _busy = false;
  var _savedRange = null;

  function ocrBridge() {
    if (typeof window !== 'undefined' && window.biluDesktop &&
        typeof window.biluDesktop.ocrRecognize === 'function') return window.biluDesktop;
    return null;
  }
  /* R95 真机轮定：打开笔录页时后台预热（现预热主进程会话），首点只剩识别。
   * 静默失败（预热不成时首点再走懒加载，不弹提示）。 */
  function prewarm() {
    try {
      var b = ocrBridge();
      if (b && b.ocrPrewarm) { var p = b.ocrPrewarm(); if (p && p.catch) p.catch(function () {}); }
    } catch (e) {}
  }
  /* 会话在主进程常驻；渲染器侧无可停的 worker，保留接口供调用方兼容。 */
  function terminateWorker() {}
  /* 引擎固定 PP-OCRv6，语言/核心不可换；保留接口，调用方无需改。 */
  function setLangs(langs) { return Promise.resolve(); }
  function setCorePreference(core) { return Promise.resolve(); }
  function getState() {
    return { core: 'onnx', langs: 'ppocrv6', ready: _ready,
      lastProgress: _lastMs ? ('last ' + _lastMs + 'ms') : '' };
  }

  /* ---------- 图像预处理 ---------- */
  function loadImageFile(file) {
    return new Promise(function (res, rej) {
      var url = URL.createObjectURL(file);
      var img = new Image();
      img.onload = function () { URL.revokeObjectURL(url); res(img); };
      img.onerror = function () { URL.revokeObjectURL(url); rej(new Error('图片打不开')); };
      img.src = url;
    });
  }
  /* 图片解码（canvas）：PNG/JPEG 均可；createImageBitmap 带 from-image 时
   * 按 EXIF 纠正方向（手机拍的证件照），不支持时退化到 <img>。
   * 大图限 2000px（det 内部会把短边放大到 736 再识别，小图不用预放大）；
   * 返回 {w, h, data: Uint8ClampedArray RGBA}，经 IPC 发给主进程。 */
  function drawToPixels(src, w, h) {
    var maxDim = Math.max(w, h), scale = maxDim > 2000 ? 2000 / maxDim : 1;
    var cw = Math.max(1, Math.round(w * scale)), ch = Math.max(1, Math.round(h * scale));
    var cv = document.createElement('canvas');
    cv.width = cw; cv.height = ch;
    var ctx = cv.getContext('2d');
    ctx.drawImage(src, 0, 0, cw, ch);
    var d = ctx.getImageData(0, 0, cw, ch);
    return { w: cw, h: ch, data: d.data };
  }
  function fileToPixels(file) {
    return new Promise(function (res, rej) {
      if (typeof createImageBitmap === 'function') {
        createImageBitmap(file, { imageOrientation: 'from-image' }).then(function (bmp) {
          try { res(drawToPixels(bmp, bmp.width, bmp.height)); }
          catch (e) { rej(e); }
          try { bmp.close(); } catch (e) {}
        }).catch(function () { loadImageFile(file).then(function (img) {
          try { res(drawToPixels(img, img.naturalWidth || img.width, img.naturalHeight || img.height)); }
          catch (e) { rej(e); }
        }).catch(rej); });
        return;
      }
      loadImageFile(file).then(function (img) {
        try { res(drawToPixels(img, img.naturalWidth || img.width, img.naturalHeight || img.height)); }
        catch (e) { rej(e); }
      }).catch(rej);
    });
  }
  /* 主进程返回：{ok, text, lines:[{text, confidence, box, cells}], confidence,
   * engine, ms, deskewDeg, cells}。归一化成调用方沿用的形状
   * {text, lines:[{text, confidence}], confidence, core, langs, ms, deskewDeg, cells}。 */
  function normResult(r) {
    if (!r || r.ok === false) throw new Error((r && r.error) || 'OCR 识别失败');
    _ready = true;
    var lines = (r.lines || []).map(function (l) {
      return { text: String(l.text || '').replace(/[\s　]+$/g, ''),
        confidence: Math.round(l.confidence || 0) };
    }).filter(function (l) { return l.text; });
    var conf = 0;
    if (lines.length) {
      conf = Math.round(lines.reduce(function (a, l) { return a + l.confidence; }, 0) / lines.length);
    }
    return { text: lines.map(function (l) { return l.text; }).join('\n'), lines: lines,
      confidence: conf, core: 'onnx', langs: 'ppocrv6',
      ms: r.ms || 0, deskewDeg: r.deskewDeg || 0, cells: r.cells || 0 };
  }
  function recognizePixels(px) {
    var b = ocrBridge();
    if (!b) return Promise.reject(new Error('OCR 主进程桥未就绪（biluDesktop.ocrRecognize 缺失）'));
    var t0 = Date.now();
    return b.ocrRecognize({ w: px.w, h: px.h, data: px.data.buffer }).then(function (r) {
      _lastMs = Date.now() - t0;
      return normResult(r);
    });
  }
  function recognizeFile(file, opts) {
    return fileToPixels(file).then(recognizePixels);
  }
  function recognizeBlob(blob, opts) {
    return fileToPixels(blob).then(recognizePixels);
  }

  /* ---------- 文件选择（只用来打开系统选文件框） ---------- */
  function pickImage(opts) {
    opts = opts || {};
    return new Promise(function (resolve) {
      var inp = document.createElement('input');
      inp.type = 'file';
      inp.accept = 'image/*';
      if (opts.multiple) inp.multiple = true;
      inp.style.cssText = 'position:fixed;left:-9999px;top:0;';
      document.body.appendChild(inp);
      var finished = false;
      function finish() {
        if (finished) return;
        finished = true;
        var files = Array.prototype.slice.call(inp.files || []);
        window.removeEventListener('focus', onFocus);
        inp.remove();
        resolve(files);
      }
      function onFocus() { setTimeout(finish, 250); }
      inp.addEventListener('change', finish);
      inp.addEventListener('cancel', finish);
      window.addEventListener('focus', onFocus, { once: true });
      /* 打开系统选文件框，不是导航模拟点击（铁律只禁导航模拟点击）。 */
      inp.click();
    });
  }

  /* ---------- 纯解析：身份证/驾驶证文本（Node 可测） ---------- */
  function pad2(n) { n = String(n); return n.length < 2 ? '0' + n : n; }
  function stripSpaces(s) { return String(s == null ? '' : s).replace(/[\s　]+/g, ''); }
  /* text：OCR 全文；validate：JJ.validate（不传则用 window.JJ.validate）；
   * lines：OCR 行文本数组（驾驶证姓名无“姓名”标签时用首行兜底）。 */
  function parseIdCardText(text, validate, lines) {
    var t = stripSpaces(text);
    var f = { name: '', sex: '', ethnic: '', birth: '', address: '', idNo: '', idType: '' };
    var flags = { idBad: false, birthMismatch: false, sexMismatch: false, nameGuess: false };
    if (/驾驶证|准驾车型|机动车/.test(t)) f.idType = '机动车驾驶证';
    else if (/居民身份证|公民身份号码/.test(t)) f.idType = '居民身份证';
    var m = t.match(/姓名(.{2,12}?)(?:性别|民族|出生|住址|公民身份号码|住|驾)/);
    if (m) f.name = m[1].replace(/[^\u4e00-\u9fa5·]/g, '');
    if (!f.name && lines) {
      for (var i = 0; i < Math.min(lines.length, 4); i++) {
        var ln = stripSpaces(lines[i] || '');
        if (/^[\u4e00-\u9fa5·]{2,4}$/.test(ln)) { f.name = ln; flags.nameGuess = true; break; }
      }
    }
    m = t.match(/性别([男女])/); if (m) f.sex = m[1];
    /* 族字可省（OCR 常把“汉族”读成“汉”）：取 1–4 字，统一补“族”。 */
    m = t.match(/民族([\u4e00-\u9fa5]{1,4}?)族?/); if (m) f.ethnic = m[1] + '族';
    m = t.match(/出生(\d{4})年(\d{1,2})月(\d{1,2})日/);
    if (m) f.birth = m[1] + '-' + pad2(m[2]) + '-' + pad2(m[3]);
    /* 住址到下一个标签为止（驾驶证上住址后常跟出生日期/有效期限）。 */
    m = t.match(/住址(.+?)(?:公民身份号码|出生日期|有效期限|准驾车型|证号|性别|民族|姓名|$)/); if (m) f.address = m[1];
    /* 号码左右都不能紧贴数字：16 位银行卡号里会切出 15 位子串（F3 误报），
     * 19 位长号里会切出 18 位子串；左侧加 (^|[^\d]) 守卫。 */
    m = t.match(/(?:^|[^\d])(\d{17}[\dXx])/);
    if (!m) m = t.match(/(?:^|[^\d])(\d{15})(?!\d)/);
    if (m) f.idNo = m[1].toUpperCase();
    var v = validate || null;
    if (!v && typeof window !== 'undefined' && window.JJ && window.JJ.validate) v = window.JJ.validate;
    if (f.idNo && v && typeof v.checkId === 'function') {
      var chk = null;
      try { chk = v.checkId(f.idNo); } catch (e) {}
      if (chk) {
        if (chk.state !== 'ok') { flags.idBad = true; }
        else {
          /* 号码自洽（校验码通过）时，以号码推导的出生/性别为准。 */
          if (chk.birth) {
            if (f.birth && f.birth !== chk.birth) flags.birthMismatch = true;
            f.birth = chk.birth;
          }
          if (chk.sex) {
            if (f.sex && f.sex !== chk.sex) flags.sexMismatch = true;
            f.sex = chk.sex;
          }
        }
      }
    }
    return { fields: f, flags: flags };
  }

  /* ---------- 通用确认对话框（复用 #appDlg 壳，绝不用 window.confirm） ---------- */
  var _confirmOnClose = null;
  function closeOcrDialog() {
    var m = $('appDlgMask');
    if (m && m.parentElement) m.parentElement.removeChild(m);
    if (_confirmOnClose) { var f = _confirmOnClose; _confirmOnClose = null; try { f(); } catch (e) {} }
  }
  /* opts: {title, warn, thumb, body, buttons:[{label,cls,id,disabled,onClick}]}
   * 不传 buttons 时默认 [取消, fillLabel]。对话框打开时 #appDlg 已存在则不抢。 */
  function openConfirm(opts) {
    if (document.getElementById('appDlg')) return null;
    _confirmOnClose = opts.onClose || null;
    var mask = el('div'); mask.id = 'appDlgMask';
    mask.setAttribute('style', 'position: fixed; z-index: 400; display: flex; align-items: center; justify-content: center;');
    var dlg = el('div'); dlg.id = 'appDlg';
    dlg.setAttribute('style', 'min-width: 560px; max-width: 860px; max-height: 82vh; overflow: auto; padding: 20px 20px 16px;');
    var title = el('div', null, opts.title || '确认'); title.id = 'appDlgTitle';
    dlg.appendChild(title);
    if (opts.warn) { var msg = el('div', null, opts.warn); msg.id = 'appDlgMsg'; dlg.appendChild(msg); }
    if (opts.thumb) {
      var im = el('img'); im.src = opts.thumb;
      im.setAttribute('style', 'max-width:100%;max-height:180px;display:block;margin:0 auto 12px;border:1px solid var(--border,#ddd);border-radius:6px;');
      dlg.appendChild(im);
    }
    if (opts.body) dlg.appendChild(opts.body);
    var btns = el('div'); btns.id = 'appDlgBtns';
    var btnsSpec = opts.buttons || [
      { label: '取消', cls: 'btn', id: 'appDlgCancel', onClick: function () { closeOcrDialog(); } },
      { label: opts.fillLabel || '填入', cls: 'btn primary', id: 'appDlgOk', onClick: function () { if (opts.onFill) opts.onFill(); } }
    ];    btnsSpec.forEach(function (b) {
      var btn = el('button', b.cls || 'btn', b.label);
      btn.type = 'button';
      if (b.id) btn.id = b.id;
      if (b.disabled) btn.disabled = true;
      btn.addEventListener('click', function () { if (b.onClick) b.onClick(); });
      btns.appendChild(btn);
    });
    dlg.appendChild(btns);
    mask.appendChild(dlg);
    document.body.appendChild(mask);
    mask.addEventListener('click', function (ev) { if (ev.target === mask) closeOcrDialog(); });
    dlg.addEventListener('keydown', function (ev) {
      if (ev.key === 'Escape') { ev.preventDefault(); closeOcrDialog(); }
    });
    return dlg;
  }
  function setBtnBusy(btn, busy, busyText) {
    if (!btn) return;
    if (busy) {
      if (btn.dataset.ocrOrig == null) btn.dataset.ocrOrig = btn.textContent;
      btn.disabled = true;
      btn.textContent = busyText || '识别中…';
    } else {
      btn.disabled = false;
      if (btn.dataset.ocrOrig != null) btn.textContent = btn.dataset.ocrOrig;
    }
  }
  /* 原生 setter + input/change 事件（jjSetInputVal 写法），走自动保存链路。 */
  function setFieldValue(elm, v) {
    if (!elm) return false;
    if (elm.tagName === 'SELECT') {
      var ok = false;
      for (var i = 0; i < elm.options.length; i++) {
        if (elm.options[i].value === v || elm.options[i].text === v) { ok = true; break; }
      }
      if (!ok) return false;
    }
    var proto = elm.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype
      : elm.tagName === 'SELECT' ? HTMLSelectElement.prototype
      : HTMLInputElement.prototype;
    var setter = Object.getOwnPropertyDescriptor(proto, 'value').set;
    setter.call(elm, v);
    elm.dispatchEvent(new Event('input', { bubbles: true }));
    elm.dispatchEvent(new Event('change', { bubbles: true }));
    return true;
  }

  /* ---------- 入口 ① 证件 ---------- */
  var ID_TARGETS = {
    inq: { label: '被询问人', domicile: 'fDomicile', fields: [
      { key: 'name', label: '姓名', elm: 'fName' },
      { key: 'sex', label: '性别', elm: 'fSex', type: 'select', options: ['男', '女'] },
      { key: 'ethnic', label: '民族', elm: 'fEthnic', type: 'text' },
      /* 出生日期不进映射：询问表单没有出生日期栏（#fBirth 不存在），
       * 出生/年龄由身份证号推导（__bzlSyncAgeField 自动填 #fAge）；设计 §5.1
       * 的映射表里也没有出生日期。之前映射到不存在的 fBirth，填入时静默跳过。 */
      { key: 'address', label: '现住址', elm: 'fAddress' },
      { key: 'idNo', label: '身份证号', elm: 'fIdNo', sensitive: true },
      { key: 'idType', label: '证件种类', elm: 'fIdType', type: 'select',
        options: ['居民身份证', '居民户口簿', '护照', '港澳居民来往内地通行证',
          '台湾居民来往大陆通行证', '军官证', '士兵证', '人民警察证',
          '机动车驾驶证', '工作证', '其他证件'] }
    ] },
    po: { label: '指认人', fields: [
      { key: 'name', label: '姓名', elm: 'poName' },
      { key: 'sex', label: '性别', elm: 'poSex', type: 'select', options: ['男', '女'] },
      { key: 'idNo', label: '身份证号', elm: 'poIdNo', sensitive: true },
      { key: 'idType', label: '证件种类', elm: 'poIdType', type: 'select',
        options: ['居民身份证', '居民户口簿', '护照', '港澳居民来往内地通行证',
          '台湾居民来往大陆通行证', '军官证', '士兵证', '人民警察证',
          '机动车驾驶证', '工作证', '其他证件'] },
      { key: 'address', label: '户籍所在地', elm: 'poDomicile' }
    ] },
    idt: { label: '辨认人', fields: [
      { key: 'name', label: '姓名', elm: 'idtName' },
      { key: 'sex', label: '性别', elm: 'idtSex', type: 'select', options: ['男', '女'] },
      { key: 'idNo', label: '身份证号', elm: 'idtIdNo', sensitive: true },
      { key: 'idType', label: '证件种类', elm: 'idtIdType', type: 'select',
        options: ['居民身份证', '居民户口簿', '护照', '港澳居民来往内地通行证',
          '台湾居民来往大陆通行证', '军官证', '士兵证', '人民警察证',
          '机动车驾驶证', '工作证', '其他证件'] },
      { key: 'address', label: '住址', elm: 'idtAddr' }
    ] }
  };
  function openIdCard(target, btn) {
    if (_busy) return;
    var def = ID_TARGETS[target];
    if (!def) return;
    _busy = true; setBtnBusy(btn, true);
    pickImage().then(function (files) {
      if (!files.length) { _busy = false; setBtnBusy(btn, false); return; }
      var file = files[0];
      var thumb = URL.createObjectURL(file);
      recognizeFile(file).then(function (res) {
        _busy = false; setBtnBusy(btn, false);
        var parsed = parseIdCardText(res.text, null, res.lines.map(function (l) { return l.text; }));
        /* F3：一个字段都没解析出来（无号图/非证件图）→ toast，不开确认框。 */
        var anyField = Object.keys(parsed.fields).some(function (k) { return !!parsed.fields[k]; });
        if (!anyField) {
          URL.revokeObjectURL(thumb);
          toast('未识别出证件信息，请换一张更清晰的证件照片（身份证或驾驶证）。');
          return;
        }
        showIdCardDialog(target, def, file.name, thumb, res, parsed);
      }).catch(function (e) {
        _busy = false; setBtnBusy(btn, false);
        URL.revokeObjectURL(thumb);
        toast('识别失败，请重试或手输（' + (e && e.message ? e.message : e) + '）。');
      });
    });
  }
  function showIdCardDialog(target, def, fileName, thumb, res, parsed) {
    var warnLines = [];
    warnLines.push('图片：' + fileName + '　整体置信度 ' + res.confidence + '%（' + res.core + ' 核心）');
    if (res.confidence < 70) warnLines.push('整体置信度偏低，请逐字核对后点填入。');
    var lowLines = res.lines.filter(function (l) { return l.confidence < 60; });
    if (lowLines.length) {
      warnLines.push('以下行置信度偏低，请重点核对：' +
        lowLines.slice(0, 5).map(function (l) { return '「' + l.text + '」'; }).join('、'));
    }
    if (parsed.flags.idBad) warnLines.push('身份证号校验未通过，该字段不会填入，请核对原图后手填。');
    if (parsed.flags.birthMismatch) warnLines.push('识别的出生日期与身份证号不符，已按身份证号为准。');
    if (parsed.flags.sexMismatch) warnLines.push('识别的性别与身份证号不符，已按身份证号为准。');
    if (parsed.flags.nameGuess) warnLines.push('姓名无“姓名”标签，按首行推测，请核对。');
    warnLines.push('身份证号请逐字核对后点填入；已手填的字段默认不覆盖（可勾选覆盖）。');
    var body = el('div');
    body.setAttribute('style', 'display:flex;flex-direction:column;gap:8px;');
    var rows = {};
    def.fields.forEach(function (fd) {
      var row = el('div');
      row.setAttribute('style', 'display:flex;align-items:center;gap:8px;');
      var lab = el('label', null, fd.label + '：');
      lab.setAttribute('style', 'width:76px;flex:none;text-align:right;font-size:13px;');
      var cur = $(fd.elm);
      var curVal = cur ? String(cur.value || '') : '';
      var recVal = parsed.fields[fd.key] || '';
      var input;
      if (fd.type === 'select') {
        input = el('select');
        fd.options.forEach(function (o) {
          var op = el('option', null, o);
          op.value = o;
          input.appendChild(op);
        });
        input.value = recVal;
      } else {
        input = el('input');
        input.type = 'text';
        input.value = recVal;
        if (fd.key === 'idNo') input.maxLength = 18;
        if (fd.key === 'birth') input.placeholder = 'YYYY-MM-DD';
      }
      input.setAttribute('style', 'flex:1;padding:5px 8px;border:1px solid var(--border,#ccc);border-radius:6px;font-size:13px;background:var(--input-bg,#fff);color:var(--text,#111);');
      input.dataset.field = fd.key;
      if (parsed.flags.idBad && fd.key === 'idNo') input.disabled = true;
      var chk = el('input'); chk.type = 'checkbox';
      chk.dataset.fill = fd.key;
      /* 已手填且与识别值不同 → 默认不覆盖；空字段或相同 → 默认填入。 */
      chk.checked = !curVal || curVal === recVal;
      if (!recVal) chk.checked = false;
      if (parsed.flags.idBad && fd.key === 'idNo') chk.checked = false;
      var chkLab = el('label', null, '填入');
      chkLab.setAttribute('style', 'font-size:12px;color:var(--text-sub,#555);flex:none;display:flex;align-items:center;gap:3px;');
      chkLab.appendChild(chk);
      var curNote = el('span', null, curVal ? '现有：' + curVal : '现有：（空）');
      curNote.setAttribute('style', 'font-size:12px;color:var(--muted,#888);flex:none;max-width:180px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;');
      row.appendChild(lab); row.appendChild(input); row.appendChild(chkLab); row.appendChild(curNote);
      body.appendChild(row);
      rows[fd.key] = { input: input, chk: chk, fd: fd };
    });
    var syncDom = null;
    if (def.domicile) {
      var dom = $(def.domicile);
      var domVal = dom ? String(dom.value || '') : '';
      var syncRow = el('div');
      syncRow.setAttribute('style', 'display:flex;align-items:center;gap:8px;margin-top:4px;');
      syncDom = el('input'); syncDom.type = 'checkbox';
      syncDom.checked = false;
      var syncLab = el('label', null, '同时填入户籍所在地（同上）' + (domVal ? '（现有：' + domVal + '）' : ''));
      syncLab.setAttribute('style', 'font-size:13px;display:flex;align-items:center;gap:6px;');
      syncLab.insertBefore(syncDom, syncLab.firstChild);
      syncRow.appendChild(syncLab);
      body.appendChild(syncRow);
    }
    var dlg = openConfirm({
      title: '识别证件——' + def.label + '（请逐字核对后点填入）',
      warn: warnLines.join('\n'),
      thumb: thumb,
      body: body,
      onClose: function () { URL.revokeObjectURL(thumb); },
      fillLabel: '填入',
      onFill: function () {
        var filled = [], skipped = [];
        Object.keys(rows).forEach(function (key) {
          var r = rows[key];
          if (!r.chk.checked) return;
          var v = String(r.input.value || '').replace(/^[ \s　]+|[ \s　]+$/g, '');
          if (!v) return;
          var elm = $(r.fd.elm);
          if (!elm) { skipped.push(r.fd.label); return; }
          if (setFieldValue(elm, v)) filled.push(r.fd.label);
          else skipped.push(r.fd.label + '（无此选项）');
        });
        if (syncDom && syncDom.checked) {
          var addrElm = $('fAddress'), domElm = $(def.domicile);
          if (addrElm && domElm) {
            var av = String(addrElm.value || '');
            if (av && setFieldValue(domElm, av)) filled.push('户籍所在地');
          }
        }
        /* D133-②：填入是程序化写表（合成事件不置脏），填完即标脏并排
         * 自动保存——值不再只存于 DOM，切签前已落盘。只在确实填入了
         * 字段时调；一个都没填入时不误脏。 */
        if (filled.length && typeof window.__bzlNoteFormEdit === 'function') {
          try { window.__bzlNoteFormEdit(); } catch (_nfe) {}
        }
        closeOcrDialog();
        toast('已填入：' + (filled.join('、') || '无') +
          (skipped.length ? '；未填入：' + skipped.join('、') : '') + '，请核对。');
      }
    });
    if (!dlg) { URL.revokeObjectURL(thumb); return; }
  }

  /* ---------- 通用文本确认框（入口 ③ ④ 共用） ---------- */
  /* opts: {title, warn, text, lines, thumb, fillLabel, onFill(text)} */
  function openTextConfirm(opts) {
    var warn = opts.warn || '';
    if (opts.lines) {
      var low = opts.lines.filter(function (l) { return l.confidence < 60; });
      if (low.length) {
        warn += (warn ? '\n' : '') + '以下行置信度偏低，请重点核对：' +
          low.slice(0, 5).map(function (l) { return '「' + l.text + '」'; }).join('、');
      }
    }
    var body = el('div');
    var ta = el('textarea');
    ta.value = opts.text || '';
    ta.setAttribute('style', 'width:100%;min-height:180px;padding:8px;border:1px solid var(--border,#ccc);border-radius:6px;font-size:13px;line-height:1.6;font-family:inherit;box-sizing:border-box;background:var(--input-bg,#fff);color:var(--text,#111);');
    body.appendChild(ta);
    var dlg = openConfirm({
      title: opts.title || '识别结果',
      warn: warn,
      thumb: opts.thumb || null,
      body: body,
      fillLabel: opts.fillLabel || '确认',
      onFill: function () {
        var v = ta.value;
        closeOcrDialog();
        if (opts.onFill) opts.onFill(v);
      }
    });
    if (dlg) {
      try { ta.focus(); ta.setSelectionRange(ta.value.length, ta.value.length); } catch (e) {}
    }
    return dlg;
  }

  /* ---------- 入口 ⑤ 编辑器截图识别 ---------- */
  function saveSelection() {
    try {
      var sel = window.getSelection();
      if (sel && sel.rangeCount) {
        var r = sel.getRangeAt(0);
        var f = $('fBody');
        if (f && f.contains(r.startContainer)) return r.cloneRange();
      }
    } catch (e) {}
    return null;
  }
  /* 光标处插入纯文本（bzl-law.js citeIntoDraft 同款：execCommand + input
   * 事件 → 现有自动保存接管；对话框抢走焦点前已存 Range，插入前恢复）。 */
  function insertTextAtCursor(text) {
    var f = $('fBody');
    if (!f || !text) return false;
    /* 编辑器不可见（在首页/案件页，fBody 被 display:none 藏着）→ 不写，
     * 避免写进隐藏的正文。 */
    if (!f.offsetParent) return false;
    var sel = window.getSelection();
    if (_savedRange) {
      try {
        sel.removeAllRanges();
        sel.addRange(_savedRange);
      } catch (e) {}
    } else {
      /* 设计 §5.5：无光标时追加到正文末尾。 */
      try {
        var r = document.createRange();
        r.selectNodeContents(f);
        r.collapse(false);
        sel.removeAllRanges();
        sel.addRange(r);
      } catch (e) {}
    }
    try { f.focus(); } catch (e) {}
    if (document.activeElement !== f) return false;
    var ok = false;
    try { ok = document.execCommand('insertText', false, text); } catch (e) {}
    if (!ok) {
      try {
        var sel2 = window.getSelection();
        if (sel2 && sel2.rangeCount) {
          var r = sel2.getRangeAt(0);
          r.deleteFromDocument();
          var n = document.createTextNode(text);
          r.insertNode(n);
          r.setStartAfter(n); r.collapse(true);
          sel2.removeAllRanges(); sel2.addRange(r);
          ok = true;
        }
      } catch (e2) {}
    }
    if (ok) { try { f.dispatchEvent(new Event('input', { bubbles: true })); } catch (e) {} }
    return ok;
  }
  function openScreenshotInsert(btn) {
    _savedRange = saveSelection();
    var body = el('div');
    body.setAttribute('style', 'display:flex;flex-direction:column;gap:8px;');
    var status = el('div', null, '请选一张图片，或在此按 Ctrl+V 粘贴截图（Win+Shift+S 截屏后）。');
    status.setAttribute('style', 'font-size:13px;color:var(--muted,#555);line-height:1.6;');
    var ta = el('textarea');
    ta.placeholder = '识别出的文字会出现在这里，可编辑后再插入。';
    ta.setAttribute('style', 'width:100%;min-height:160px;padding:8px;border:1px solid var(--border,#ccc);border-radius:6px;font-size:13px;line-height:1.6;font-family:inherit;box-sizing:border-box;background:var(--input-bg,#fff);color:var(--text,#111);');
    body.appendChild(status);
    body.appendChild(ta);
    var insertBtn = null;
    var dlg = openConfirm({
      title: '截图识别——插入到光标处',
      warn: '只插纯文本，不插图片；插入后走现有自动保存（右上角“已自动保存”）。',
      body: body,
      buttons: [
        { label: '选择图片文件', cls: 'btn', id: 'appDlgPick', onClick: function () {
          if (_busy) return;
          _busy = true; status.textContent = '选择图片…';
          pickImage().then(function (files) {
            if (!files.length) { _busy = false; status.textContent = '已取消，请选一张图片，或在此按 Ctrl+V 粘贴截图。'; return; }
            status.textContent = '识别中…';
            recognizeFile(files[0]).then(function (res) {
              _busy = false;
              ta.value = res.text || '';
              /* 设计 §6：无文字 → toast，不开确认框（本框是输入面，留在原地可再试）。 */
              if (!res.text) { toast('未识别到文字。'); }
              status.textContent = res.text
                ? '识别完成（置信度 ' + res.confidence + '%，' + res.core + ' 核心），可编辑后点 [插入到光标处]。'
                : '未识别到文字，请换一张更清晰的图片。';
              if (insertBtn) insertBtn.disabled = !res.text;
              if (res.text) { try { ta.focus(); } catch (e) {} }
            }).catch(function (e) {
              _busy = false;
              status.textContent = '识别失败：' + (e && e.message ? e.message : e);
            });
          });
        } },
        { label: '插入到光标处', cls: 'btn primary', id: 'appDlgInsert', disabled: true, onClick: function () {
          var v = ta.value;
          if (!v) { toast('没有可插入的文字。'); return; }
          if (insertTextAtCursor(v)) {
            closeOcrDialog();
            toast('已插入到光标处。');
          } else {
            toast('请先点进笔录正文，再点 [截图识别]。');
          }
        } },
        { label: '取消', cls: 'btn', id: 'appDlgCancel', onClick: function () { closeOcrDialog(); } }
      ]
    });
    if (!dlg) return;
    insertBtn = dlg.querySelector('#appDlgInsert');
    dlg.addEventListener('paste', function (ev) {
      var items = (ev.clipboardData && ev.clipboardData.items) || [];
      var file = null;
      for (var i = 0; i < items.length; i++) {
        if (items[i].type && items[i].type.indexOf('image/') === 0) {
          file = items[i].getAsFile();
          break;
        }
      }
      if (!file) {
        /* F12：粘贴了但剪贴板里没有图片 → toast；粘贴进文本框的是正常
         * 文字编辑，放行（不 preventDefault）。 */
        if (ev.target !== ta) toast('剪贴板里没有图片，请先截图（Win+Shift+S）再粘贴。');
        return;
      }
      if (_busy) return;
      ev.preventDefault();
      _busy = true;
      status.textContent = '识别中…';
      recognizeFile(file).then(function (res) {
        _busy = false;
        ta.value = res.text || '';
        if (!res.text) { toast('未识别到文字。'); }
        status.textContent = res.text
          ? '识别完成（置信度 ' + res.confidence + '%，' + res.core + ' 核心），可编辑后点 [插入到光标处]。'
          : '未识别到文字，请换一张更清晰的图片。';
        if (insertBtn) insertBtn.disabled = !res.text;
        if (res.text) { try { ta.focus(); } catch (e) {} }
      }).catch(function (e) {
        _busy = false;
        status.textContent = '识别失败：' + (e && e.message ? e.message : e);
      });
    });
    try { ta.focus(); } catch (e) {}
  }

  /* ---------- 对外接口 ---------- */
  if (typeof window !== 'undefined') {
    window.__bzlOcr = {
      recognizeFile: recognizeFile,
      recognizeBlob: recognizeBlob,
      pickImage: pickImage,
      parseIdCardText: parseIdCardText,
      openIdCard: openIdCard,
      openTextConfirm: openTextConfirm,
      openConfirm: openConfirm,
      closeDialog: closeOcrDialog,
      openScreenshotInsert: openScreenshotInsert,
      insertTextAtCursor: insertTextAtCursor,
      setLangs: setLangs,
      setCorePreference: setCorePreference,
      getState: getState,
      prewarm: prewarm,
      terminate: terminateWorker
    };
    try {
      window.addEventListener('pagehide', function () { terminateWorker(); });
    } catch (e) {}
  }
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = { parseIdCardText: parseIdCardText, stripSpaces: stripSpaces };
  }
})();
