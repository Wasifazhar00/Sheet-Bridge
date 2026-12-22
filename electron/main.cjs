const { app, BrowserWindow, dialog, ipcMain, protocol, shell } = require("electron");
const fs = require("fs");
const path = require("path");

const isDev = process.env.ELECTRON_DEV === "true";
const APP_PROTOCOL = "app";
const APP_HOST = "sheetbridge";
const DIST_DIR = path.join(__dirname, "..", "dist");

const MIME_TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".mjs": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".svg": "image/svg+xml",
  ".ico": "image/x-icon",
  ".pdf": "application/pdf",
  ".wasm": "application/wasm",
  ".woff": "font/woff",
  ".woff2": "font/woff2",
  ".gz": "application/octet-stream",
  ".map": "application/json; charset=utf-8",
};

// Register a secure standard scheme so PDF.js ES module workers, fetch("./assets/..."),
// IndexedDB, and localStorage behave identically to an installed production web origin — 100% offline.
protocol.registerSchemesAsPrivileged([
  {
    scheme: APP_PROTOCOL,
    privileges: {
      standard: true,
      secure: true,
      supportFetchAPI: true,
      corsEnabled: true,
      stream: true,
    },
  },
]);

if (process.platform === "win32") {
  app.setAppUserModelId("com.sheetbridge.desktop");
}

let mainWindow = null;

function registerLocalDistProtocol() {
  protocol.handle(APP_PROTOCOL, async (request) => {
    try {
      const parsed = new URL(request.url);
      let relPath = decodeURIComponent(parsed.pathname || "/");
      if (relPath === "/" || relPath === "") {
        relPath = "/index.html";
      }
      const normalized = path.normalize(relPath).replace(/^([/\\])+/, "");
      let filePath = path.resolve(DIST_DIR, normalized);

      // Guard against path traversal outside dist/
      const distRoot = path.resolve(DIST_DIR) + path.sep;
      if (!filePath.startsWith(distRoot) && filePath !== path.resolve(DIST_DIR)) {
        return new Response("Forbidden", { status: 403 });
      }

      if (!fs.existsSync(filePath) || fs.statSync(filePath).isDirectory()) {
        // Only fall back to index.html for extension-less SPA routes
        if (!path.extname(filePath)) {
          filePath = path.resolve(DIST_DIR, "index.html");
        } else {
          return new Response("Not Found", { status: 404 });
        }
      }

      const data = await fs.promises.readFile(filePath);
      const ext = path.extname(filePath).toLowerCase();
      const contentType = MIME_TYPES[ext] || "application/octet-stream";

      return new Response(data, {
        status: 200,
        headers: {
          "Content-Type": contentType,
          "Cache-Control": ext === ".html" ? "no-cache" : "public, max-age=31536000, immutable",
        },
      });
    } catch {
      return new Response("Internal Error", { status: 500 });
    }
  });
}

function createMainWindow() {
  const win = new BrowserWindow({
    width: 1320,
    height: 860,
    minWidth: 960,
    minHeight: 620,
    show: false,
    title: "SheetBridge — Offline PDF to Excel",
    backgroundColor: "#F6F7F9",
    autoHideMenuBar: true,
    icon: path.join(DIST_DIR, "pwa-512x512.png"),
    webPreferences: {
      preload: path.join(__dirname, "preload.cjs"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      spellcheck: false,
      backgroundThrottling: false,
    },
  });

  mainWindow = win;

  win.once("ready-to-show", () => {
    win.show();
  });

  win.on("closed", () => {
    if (mainWindow === win) {
      mainWindow = null;
    }
  });

  // Open external links in the user's default Windows browser instead of inside the app window
  win.webContents.setWindowOpenHandler(({ url }) => {
    if (/^https?:\/\//i.test(url)) {
      shell.openExternal(url);
      return { action: "deny" };
    }
    if (/^(blob|data):/i.test(url)) {
      return { action: "allow" };
    }
    return { action: "deny" };
  });

  win.webContents.on("will-navigate", (event, url) => {
    if (/^https?:\/\//i.test(url) && !url.startsWith("http://localhost:3000")) {
      event.preventDefault();
      shell.openExternal(url);
    }
  });

  win.webContents.on("did-fail-load", (_event, errorCode, _errorDescription, _validatedURL, isMainFrame) => {
    if (isMainFrame && errorCode !== -3 && !isDev) {
      setTimeout(() => {
        if (!win.isDestroyed()) {
          win.loadURL(`${APP_PROTOCOL}://${APP_HOST}/index.html`);
        }
      }, 250);
    }
  });

  if (isDev) {
    win.loadURL("http://localhost:3000");
  } else {
    win.loadURL(`${APP_PROTOCOL}://${APP_HOST}/index.html`);
  }
}

const hasSingleInstanceLock = app.requestSingleInstanceLock();
if (!hasSingleInstanceLock) {
  app.quit();
} else {
  app.on("second-instance", () => {
    if (mainWindow) {
      if (mainWindow.isMinimized()) {
        mainWindow.restore();
      }
      mainWindow.focus();
    }
  });

  app.whenReady().then(() => {
    if (!isDev) {
      registerLocalDistProtocol();
    }
    createMainWindow();

    app.on("activate", () => {
      if (BrowserWindow.getAllWindows().length === 0) {
        createMainWindow();
      }
    });
  });

  app.on("window-all-closed", () => {
    if (process.platform !== "darwin") {
      app.quit();
    }
  });
}

// ---------- Offline Desktop Vault & Native PDF/XLSX IPC ----------

function getVaultDir() {
  const dir = path.join(app.getPath("userData"), "working-copies");
  if (!fs.existsSync(dir)) {
    fs.mkdirSync(dir, { recursive: true });
  }
  return dir;
}

function getVaultFilePath(id) {
  const safeId = String(id || "workbook").replace(/[^a-zA-Z0-9._-]/g, "_");
  return path.join(getVaultDir(), `${safeId}.xlsx`);
}

ipcMain.handle("sheetbridge:save-working-copy", async (_event, payload) => {
  try {
    const filePath = getVaultFilePath(payload?.id);
    const buf = Buffer.from(payload?.data || []);
    await fs.promises.writeFile(filePath, buf);
    return { saved: true, filePath };
  } catch (err) {
    return { saved: false, error: err && err.message ? err.message : "Failed to write working copy" };
  }
});

ipcMain.handle("sheetbridge:read-working-copy", async (_event, id) => {
  try {
    const filePath = getVaultFilePath(id);
    if (!fs.existsSync(filePath)) return null;
    const data = await fs.promises.readFile(filePath);
    return new Uint8Array(data);
  } catch {
    return null;
  }
});

ipcMain.handle("sheetbridge:delete-working-copy", async (_event, id) => {
  try {
    const filePath = getVaultFilePath(id);
    if (fs.existsSync(filePath)) {
      await fs.promises.unlink(filePath);
    }
    return true;
  } catch {
    return false;
  }
});

ipcMain.handle("sheetbridge:save-output-xlsx", async (_event, payload) => {
  try {
    const defaultName = String(payload?.fileName || "SheetBridge_Output.xlsx").replace(/[\\/:*?"<>|]/g, "_");
    const defaultPath = path.join(app.getPath("documents"), defaultName);
    const res = await dialog.showSaveDialog(mainWindow || undefined, {
      title: "Save Output Excel Workbook (Master File Untouched)",
      defaultPath,
      filters: [{ name: "Excel Workbook", extensions: ["xlsx"] }],
    });
    if (res.canceled || !res.filePath) {
      return { saved: false, canceled: true };
    }
    await fs.promises.writeFile(res.filePath, Buffer.from(payload?.data || []));
    return { saved: true, filePath: res.filePath };
  } catch (err) {
    return { saved: false, error: err && err.message ? err.message : "Failed to save Excel file" };
  }
});

ipcMain.handle("sheetbridge:export-pdf", async (_event, payload) => {
  let printWin = null;
  try {
    const defaultName = String(payload?.fileName || "SheetBridge_Forms.pdf").replace(/[\\/:*?"<>|]/g, "_");
    const defaultPath = path.join(app.getPath("documents"), defaultName);
    const saveRes = await dialog.showSaveDialog(mainWindow || undefined, {
      title: "Export Forms to PDF",
      defaultPath,
      filters: [{ name: "PDF Document", extensions: ["pdf"] }],
    });
    if (saveRes.canceled || !saveRes.filePath) {
      return { saved: false, canceled: true };
    }

    printWin = new BrowserWindow({
      show: false,
      width: 1120,
      height: 1580,
      webPreferences: {
        contextIsolation: true,
        nodeIntegration: false,
        sandbox: true,
      },
    });

    const dataUrl = `data:text/html;charset=utf-8,${encodeURIComponent(String(payload?.html || ""))}`;
    await printWin.loadURL(dataUrl);

    const marginMap = { narrow: 0.3, normal: 0.5, wide: 0.78 };
    const m = marginMap[payload?.margins] ?? 0.5;
    const pdfBuf = await printWin.webContents.printToPDF({
      printBackground: true,
      landscape: Boolean(payload?.landscape),
      pageSize: payload?.paperSize || "A4",
      margins: { top: m, bottom: m, left: m, right: m },
    });

    await fs.promises.writeFile(saveRes.filePath, pdfBuf);
    return { saved: true, filePath: saveRes.filePath };
  } catch (err) {
    return { saved: false, error: err && err.message ? err.message : "Failed to export PDF" };
  } finally {
    if (printWin && !printWin.isDestroyed()) {
      printWin.close();
    }
  }
});
