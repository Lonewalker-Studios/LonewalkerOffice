const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('lonewalker', {
  open: () => ipcRenderer.invoke('open'),
  openRef: (ref) => ipcRenderer.invoke('openRef', ref),
  save: (ref, bytes) => ipcRenderer.invoke('save', ref, bytes),
  saveAs: (name, bytes) => ipcRenderer.invoke('saveAs', name, bytes),
  pdf: (name) => ipcRenderer.invoke('pdf', name),
  version: () => ipcRenderer.invoke('version'),
  get: (url) => ipcRenderer.invoke('get', url),
  openExternal: (url) => ipcRenderer.send('openExternal', url),
  setDirty: (d) => ipcRenderer.send('dirty', !!d),
  close: () => ipcRenderer.send('close'),
  onOpenFile: (cb) => { ipcRenderer.on('file', (_e, f) => cb(f)); ipcRenderer.send('ready'); },
  onClosing: (cb) => { ipcRenderer.on('closing', () => cb()); },
});
