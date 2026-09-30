// Bridge between the desktop shell and the web app. Exposes only two event
// subscriptions (menu commands and files opened from Explorer) — no Node APIs.

const { contextBridge, ipcRenderer } = require('electron');

contextBridge.exposeInMainWorld('meebiDesktop', {
  platform: process.platform,
  onMenu(cb) {
    const h = (_e, action) => cb(action);
    ipcRenderer.on('meebi:menu', h);
    return () => ipcRenderer.removeListener('meebi:menu', h);
  },
  onOpenFile(cb) {
    const h = (_e, file) => cb(file.name, file.data);
    ipcRenderer.on('meebi:open-file', h);
    return () => ipcRenderer.removeListener('meebi:open-file', h);
  },
  version: () => ipcRenderer.invoke('meebi:version'),
});
