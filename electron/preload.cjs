const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("sheetBridgeDesktop", {
  isElectron: true,
  platform: process.platform,
  saveWorkingCopy: (payload) => ipcRenderer.invoke("sheetbridge:save-working-copy", payload),
  readWorkingCopy: (id) => ipcRenderer.invoke("sheetbridge:read-working-copy", id),
  deleteWorkingCopy: (id) => ipcRenderer.invoke("sheetbridge:delete-working-copy", id),
  saveOutputXlsx: (payload) => ipcRenderer.invoke("sheetbridge:save-output-xlsx", payload),
  exportPdf: (payload) => ipcRenderer.invoke("sheetbridge:export-pdf", payload),
});
