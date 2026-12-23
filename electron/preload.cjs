const { contextBridge, ipcRenderer } = require("electron");

contextBridge.exposeInMainWorld("sheetBridgeDesktop", {
  isElectron: true,
  platform: process.platform,
  getPortableInfo: () => ipcRenderer.invoke("sheetbridge:get-portable-info"),
  openDataFolder: () => ipcRenderer.invoke("sheetbridge:open-data-folder"),
  savePortableState: (jsonText) => ipcRenderer.invoke("sheetbridge:save-state", jsonText),
  loadPortableState: () => ipcRenderer.invoke("sheetbridge:load-state"),
  saveBackup: (payload) => ipcRenderer.invoke("sheetbridge:save-backup", payload),
  saveWorkingCopy: (payload) => ipcRenderer.invoke("sheetbridge:save-working-copy", payload),
  readWorkingCopy: (id) => ipcRenderer.invoke("sheetbridge:read-working-copy", id),
  deleteWorkingCopy: (id) => ipcRenderer.invoke("sheetbridge:delete-working-copy", id),
  saveOutputXlsx: (payload) => ipcRenderer.invoke("sheetbridge:save-output-xlsx", payload),
  exportPdf: (payload) => ipcRenderer.invoke("sheetbridge:export-pdf", payload),
});
