'use strict';

const { contextBridge, ipcRenderer } = require('electron');
const invoke = (name, ...args) => ipcRenderer.invoke('kuanlu:' + name, ...args);
contextBridge.exposeInMainWorld('biluDesktop', {
  async bzlZijinLoad() {
    const result = await invoke('load');
    if (!result.ok) throw new Error(result.error);
    return result.records;
  },
  bzlZijinSave: records => invoke('save', records),
  saveBlob: (data, name, _filter, ext) => invoke('save-blob', data, name, ext),
  exportWordDocx: (model, name) => invoke('word', model, name),
  exportPdf: (html, name) => invoke('pdf', html, name),
  ocrRecognize: input => invoke('ocr', input),
  ocrPrewarm: () => invoke('ocr-warmup')
});
contextBridge.exposeInMainWorld('kuanlu', {
  importData: (data, password) => invoke('import', data, password),
  backup: password => invoke('backup', password)
});
