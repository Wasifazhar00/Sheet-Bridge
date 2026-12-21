const { contextBridge } = require("electron");

contextBridge.exposeInMainWorld("sheetBridgeDesktop", {
  isElectron: true,
  platform: process.platform,
});
