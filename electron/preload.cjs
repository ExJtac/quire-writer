const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('quireDesktop', {
  saveDocx: (name, bytes) => ipcRenderer.invoke('quire:save-docx', name, bytes),
  saveDocm: (name, bytes) => ipcRenderer.invoke('quire:save-docm', name, bytes),
  saveDotx: (name, bytes) => ipcRenderer.invoke('quire:save-dotx', name, bytes),
  saveDotm: (name, bytes) => ipcRenderer.invoke('quire:save-dotm', name, bytes),
  saveLegacyDoc: (name, bytes) => ipcRenderer.invoke('quire:save-doc', name, bytes),
  importLegacyDoc: (bytes) => ipcRenderer.invoke('quire:import-doc', bytes),
  saveZip: (name, bytes) => ipcRenderer.invoke('quire:save-zip', name, bytes),
  saveAttachment: (name, bytes) => ipcRenderer.invoke('quire:save-attachment', name, bytes),
  print: () => ipcRenderer.invoke('quire:print'),
});
