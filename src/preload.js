'use strict';
const { contextBridge, ipcRenderer } = require('electron');

const g = (ch) => async (arg) => { const r = await ipcRenderer.invoke(ch, arg); if (!r.ok) { const e = new Error(r.error); e.status = r.status; throw e; } return r.data; };

contextBridge.exposeInMainWorld('host', {
  isElectron: true,
  platform: process.platform,
  openDialog: () => ipcRenderer.invoke('file:openDialog'),
  readFile: (p) => ipcRenderer.invoke('file:read', p),
  save: (opts) => ipcRenderer.invoke('file:save', opts),
  pickImages: () => ipcRenderer.invoke('file:pickImages'),
  exportPdf: (opts) => ipcRenderer.invoke('file:exportPdf', opts),
  capture: (rect) => ipcRenderer.invoke('app:capture', rect),
  recent: () => ipcRenderer.invoke('app:recent'),
  removeRecent: (p) => ipcRenderer.invoke('app:removeRecent', p),
  confirmClose: (o) => ipcRenderer.invoke('app:confirmClose', o),
  forceClose: () => ipcRenderer.invoke('app:forceClose'),
  newWindow: () => ipcRenderer.invoke('app:newWindow'),
  openExternal: (u) => ipcRenderer.invoke('app:openExternal', u),
  showItem: (p) => ipcRenderer.invoke('app:showItem', p),
  print: () => ipcRenderer.invoke('app:print'),
  isDark: () => ipcRenderer.invoke('app:dark'),
  minimize: () => ipcRenderer.invoke('win:minimize'),
  maximize: () => ipcRenderer.invoke('win:maximize'),
  closeWindow: () => ipcRenderer.invoke('win:close'),
  google: {
    status: g('g:status'), setClient: g('g:setClient'), clearClient: g('g:clearClient'), signIn: g('g:signIn'), signOut: g('g:signOut'), api: g('g:api'),
    pickClientFile: () => ipcRenderer.invoke('g:pickClientFile'),
  },
  on: (ch, fn) => {
    if (!['file:opened', 'app:requestClose', 'win:max', 'win:focus'].includes(ch)) return;
    ipcRenderer.on(ch, (_e, d) => fn(d));
  },
});
