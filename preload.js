'use strict';
const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('rj', {
  call: (fn, args) => ipcRenderer.invoke('gas', fn, args).then(r => {
    if (r && r.ok) return r.value;
    throw new Error((r && r.error) || 'خطأ غير معروف');
  }),
  print: html => ipcRenderer.invoke('print', html),
  saveXlsx: (rows, sheet, name) => ipcRenderer.invoke('xlsx:save', rows, sheet, name),
  alert: m => ipcRenderer.sendSync('dlg', 'alert', String(m)),
  confirm: m => ipcRenderer.sendSync('dlg', 'confirm', String(m))
});
contextBridge.exposeInMainWorld('license', {
  version: () => ipcRenderer.invoke('license:version'),
  getDeviceId: () => ipcRenderer.invoke('license:get-device-id'),
  activate: code => ipcRenderer.invoke('license:activate', code),
  status: () => ipcRenderer.invoke('license:status'),
  retry: () => ipcRenderer.invoke('license:retry'),
  openActivation: () => ipcRenderer.invoke('license:open-activation'),
  copyText: text => ipcRenderer.invoke('license:copy', String(text))
});
