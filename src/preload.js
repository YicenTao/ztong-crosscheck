const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('ztoApp', {
  openExcel: (options) => ipcRenderer.invoke('dialog:openExcel', options),
  saveExcel: () => ipcRenderer.invoke('dialog:saveExcel'),
  runReconciliation: (payload) => ipcRenderer.invoke('reconcile:run', payload),
  loadRulesExcel: (ruleFile) => ipcRenderer.invoke('rules:loadExcel', ruleFile),
  onProgress: (callback) => {
    const listener = (_event, progress) => callback(progress);
    ipcRenderer.on('reconcile:progress', listener);
    return () => ipcRenderer.removeListener('reconcile:progress', listener);
  }
});
