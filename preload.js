const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('electronAPI', {
  savePdf: (html, name) => ipcRenderer.invoke('save-pdf', html, name)
});
