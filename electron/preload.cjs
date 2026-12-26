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
  printHtml: (payload) => ipcRenderer.invoke("sheetbridge:print-html", payload),
  exportPdf: (payload) => ipcRenderer.invoke("sheetbridge:export-pdf", payload),
  checkExcelAvailable: () => ipcRenderer.invoke("sheetbridge:check-excel-available"),
  previewPdfNativeExcel: (payload) => ipcRenderer.invoke("sheetbridge:preview-pdf-native-excel", payload),
  exportPdfNativeExcel: (payload) => ipcRenderer.invoke("sheetbridge:export-pdf-native-excel", payload),
  exportBatchPdfsNativeExcel: (payload) => ipcRenderer.invoke("sheetbridge:export-batch-pdfs-native-excel", payload),
  exportFullPacketFolder: (payload) => ipcRenderer.invoke("sheetbridge:export-full-packet-folder", payload),
  openInExcel: (payload) => ipcRenderer.invoke("sheetbridge:open-in-excel", payload),
});
