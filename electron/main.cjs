const { app, BrowserWindow, dialog, ipcMain, protocol, shell } = require("electron");
const { execFile } = require("child_process");
const fs = require("fs");
const os = require("os");
const path = require("path");

const isDev = process.env.ELECTRON_DEV === "true";
const APP_PROTOCOL = "app";
const APP_HOST = "sheetbridge";
const DIST_DIR = path.join(__dirname, "..", "dist");

// Compute portable folder synchronously BEFORE Electron initializes Chromium profile/storage
// so IndexedDB, localStorage, cache, and temp files NEVER leak into C:\Users\...\AppData.
function ensureDirSyncEarly(dirPath) {
  if (!fs.existsSync(dirPath)) {
    fs.mkdirSync(dirPath, { recursive: true });
  }
  return dirPath;
}

function isWritableDirEarly(dirPath) {
  try {
    ensureDirSyncEarly(dirPath);
    const probe = path.join(dirPath, `.write-test-${process.pid}`);
    fs.writeFileSync(probe, "ok");
    fs.unlinkSync(probe);
    return true;
  } catch {
    return false;
  }
}

function resolvePortableBaseDir() {
  if (process.env.PORTABLE_EXECUTABLE_DIR && fs.existsSync(process.env.PORTABLE_EXECUTABLE_DIR)) {
    return process.env.PORTABLE_EXECUTABLE_DIR;
  }
  if (app.isPackaged) {
    return path.dirname(app.getPath("exe"));
  }
  return process.cwd();
}

const PORTABLE_ROOT_CANDIDATE = path.join(resolvePortableBaseDir(), "SheetBridge-Data");
let INITIAL_PORTABLE_DIR = PORTABLE_ROOT_CANDIDATE;
let INITIAL_IS_NEXT_TO_EXE = true;

if (isWritableDirEarly(PORTABLE_ROOT_CANDIDATE)) {
  const browserDataDir = ensureDirSyncEarly(path.join(PORTABLE_ROOT_CANDIDATE, "browser-data"));
  const portableCacheDir = ensureDirSyncEarly(path.join(PORTABLE_ROOT_CANDIDATE, "cache"));
  const portableTempDir = ensureDirSyncEarly(path.join(PORTABLE_ROOT_CANDIDATE, "temp"));
  app.setPath("userData", browserDataDir);
  app.setPath("sessionData", browserDataDir);
  app.setPath("temp", portableTempDir);
  app.commandLine.appendSwitch("disk-cache-dir", portableCacheDir);
  // Clean any leftover temp print/export files from previous crashed sessions
  try {
    for (const entry of fs.readdirSync(portableTempDir)) {
      fs.unlinkSync(path.join(portableTempDir, entry));
    }
  } catch {
    // Ignore stale temp cleanup errors
  }
} else {
  INITIAL_IS_NEXT_TO_EXE = false;
  INITIAL_PORTABLE_DIR = path.join(app.getPath("userData"), "SheetBridge-Data");
}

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
let cachedPortableDirs = null;

function ensureDir(dirPath) {
  if (!fs.existsSync(dirPath)) {
    fs.mkdirSync(dirPath, { recursive: true });
  }
  return dirPath;
}

function isWritableDir(dirPath) {
  try {
    ensureDir(dirPath);
    const probe = path.join(dirPath, `.write-test-${process.pid}`);
    fs.writeFileSync(probe, "ok");
    fs.unlinkSync(probe);
    return true;
  } catch {
    return false;
  }
}

/**
 * Resolves a self-contained portable data folder right next to the .exe
 * so moving the app + its SheetBridge-Data folder preserves everything
 * (saved master Excel copy, learning data, backups, and exports).
 */
function getPortableDirs() {
  if (cachedPortableDirs) return cachedPortableDirs;

  const dataDir = ensureDir(INITIAL_PORTABLE_DIR);
  const isNextToExe = INITIAL_IS_NEXT_TO_EXE;

  cachedPortableDirs = {
    dataDir,
    browserDataDir: ensureDir(path.join(dataDir, "browser-data")),
    tempDir: ensureDir(path.join(dataDir, "temp")),
    masterDir: ensureDir(path.join(dataDir, "master")),
    learningDir: ensureDir(path.join(dataDir, "learning")),
    backupsDir: ensureDir(path.join(dataDir, "backups")),
    exportsDir: ensureDir(path.join(dataDir, "exports")),
    isNextToExe,
  };

  return cachedPortableDirs;
}

function getPortableTempFile(prefix, ext) {
  try {
    return path.join(getPortableDirs().tempDir, `${prefix}${ext}`);
  } catch {
    return path.join(os.tmpdir(), `${prefix}${ext}`);
  }
}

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
        if (!path.extname(filePath)) {
          filePath = path.resolve(DIST_DIR, "index.html");
        } else {
          return new Response("Not Found", { status: 404 });
        }
      }

      const data = await fs.promises.readFile(filePath);
      const ext = path.extname(filePath).toLowerCase();
      const contentType = MIME_TYPES[ext] || "application/octet-stream";

      const isHashedAsset = /[\\/]assets[\\/]/.test(filePath);
      return new Response(data, {
        status: 200,
        headers: {
          "Content-Type": contentType,
          "Cache-Control": isHashedAsset ? "public, max-age=31536000, immutable" : "no-cache",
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

  win.webContents.setWindowOpenHandler(({ url }) => {
    if (/^blob:/i.test(url)) {
      return { action: "allow" };
    }
    return { action: "deny" };
  });

  win.webContents.on("will-navigate", (event, url) => {
    const isAllowedLocal =
      (isDev && url.startsWith("http://localhost:3000")) ||
      url.startsWith(`${APP_PROTOCOL}://${APP_HOST}/`);
    if (isAllowedLocal) return;
    event.preventDefault();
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
    // Initialize portable folder next to the .exe immediately on launch
    getPortableDirs();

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

// ---------- Portable Folder Vault & Native PDF/XLSX IPC ----------

const WINDOWS_RESERVED_NAME_RE = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i;

function sanitizePacketSegment(raw, maxLen = 72) {
  let cleaned = String(raw || "")
    .replace(/\.\.+/g, "_")
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[. ]+$/g, "");
  cleaned = cleaned.slice(0, maxLen).replace(/[. ]+$/g, "");
  if (!cleaned) return "Packet";
  const baseCheck = cleaned.split(".")[0];
  if (WINDOWS_RESERVED_NAME_RE.test(baseCheck)) {
    cleaned = `_${cleaned}`;
  }
  return cleaned;
}

function sanitizeSafeFileName(raw, requiredExt, fallbackStem = "SheetBridge_Output") {
  const ext = requiredExt.startsWith(".") ? requiredExt : `.${requiredExt}`;
  const rawStr = String(raw || "").trim();
  const baseName = path.basename(rawStr.replace(/\\/g, "/"));
  const withoutExt = baseName.toLowerCase().endsWith(ext.toLowerCase())
    ? baseName.slice(0, -ext.length)
    : baseName;
  const safeStem = sanitizePacketSegment(withoutExt || fallbackStem, 110);
  return `${safeStem}${ext}`;
}

function resolveInsideDir(baseDir, fileName) {
  const safeName = sanitizePacketSegment(path.basename(String(fileName || "").replace(/\\/g, "/")), 120);
  const resolvedBase = path.resolve(baseDir);
  const fullPath = path.resolve(resolvedBase, safeName);
  const baseWithSep = resolvedBase.endsWith(path.sep) ? resolvedBase : resolvedBase + path.sep;
  if (!fullPath.startsWith(baseWithSep)) {
    throw new Error("Invalid output file path.");
  }
  return fullPath;
}

function lockDownHiddenWindow(win) {
  win.webContents.setWindowOpenHandler(() => ({ action: "deny" }));
  win.webContents.on("will-navigate", (event) => {
    event.preventDefault();
  });
}

function getMasterFilePath(id) {
  const rawId = String(id || "workbook").replace(/[^a-zA-Z0-9._-]/g, "_").replace(/\.\.+/g, "_");
  const safeName = sanitizeSafeFileName(rawId, ".xlsx", "workbook");
  return resolveInsideDir(getPortableDirs().masterDir, safeName);
}

function getStateFilePath() {
  return path.join(getPortableDirs().learningDir, "state.json");
}

ipcMain.handle("sheetbridge:get-portable-info", async () => {
  return getPortableDirs();
});

ipcMain.handle("sheetbridge:open-data-folder", async () => {
  try {
    const { dataDir } = getPortableDirs();
    const err = await shell.openPath(dataDir);
    return { opened: !err, path: dataDir, error: err || undefined };
  } catch (err) {
    return { opened: false, error: err && err.message ? err.message : "Could not open folder" };
  }
});

ipcMain.handle("sheetbridge:save-state", async (_event, jsonText) => {
  try {
    const filePath = getStateFilePath();
    await fs.promises.writeFile(filePath, String(jsonText || "{}"), "utf8");
    return { saved: true, filePath };
  } catch (err) {
    return { saved: false, error: err && err.message ? err.message : "Failed to save state" };
  }
});

ipcMain.handle("sheetbridge:load-state", async () => {
  try {
    const filePath = getStateFilePath();
    if (!fs.existsSync(filePath)) return null;
    return await fs.promises.readFile(filePath, "utf8");
  } catch {
    return null;
  }
});

function getLocalDateStamp() {
  const now = new Date();
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
}

ipcMain.handle("sheetbridge:save-backup", async (_event, payload) => {
  try {
    const defaultName = sanitizeSafeFileName(
      payload?.fileName || `SheetBridge_Backup_${getLocalDateStamp()}.json`,
      ".json",
      `SheetBridge_Backup_${getLocalDateStamp()}`
    );
    const filePath = resolveInsideDir(getPortableDirs().backupsDir, defaultName);
    await fs.promises.writeFile(filePath, String(payload?.jsonText || "{}"), "utf8");
    return { saved: true, filePath };
  } catch (err) {
    return { saved: false, error: err && err.message ? err.message : "Failed to save backup" };
  }
});

ipcMain.handle("sheetbridge:save-working-copy", async (_event, payload) => {
  try {
    const filePath = getMasterFilePath(payload?.id);
    const buf = Buffer.from(payload?.data || []);
    await fs.promises.writeFile(filePath, buf);
    return { saved: true, filePath };
  } catch (err) {
    return { saved: false, error: err && err.message ? err.message : "Failed to save master copy" };
  }
});

ipcMain.handle("sheetbridge:read-working-copy", async (_event, id) => {
  try {
    const filePath = getMasterFilePath(id);
    if (!fs.existsSync(filePath)) return null;
    const data = await fs.promises.readFile(filePath);
    return new Uint8Array(data);
  } catch {
    return null;
  }
});

ipcMain.handle("sheetbridge:delete-working-copy", async (_event, id) => {
  try {
    const filePath = getMasterFilePath(id);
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
    const defaultName = sanitizeSafeFileName(payload?.fileName, ".xlsx", "SheetBridge_Output");
    const defaultPath = resolveInsideDir(getPortableDirs().exportsDir, defaultName);
    const res = await dialog.showSaveDialog(mainWindow || undefined, {
      title: "Save Output Excel Workbook (Master File Untouched)",
      defaultPath,
      filters: [{ name: "Excel Workbook", extensions: ["xlsx"] }],
    });
    if (res.canceled || !res.filePath) {
      return { saved: false, canceled: true };
    }
    await fs.promises.writeFile(res.filePath, Buffer.from(payload?.data || []));
    try {
      shell.showItemInFolder(res.filePath);
    } catch {
      // Ignore folder reveal errors
    }
    return { saved: true, filePath: res.filePath };
  } catch (err) {
    return { saved: false, error: err && err.message ? err.message : "Failed to save Excel file" };
  }
});

async function renderHtmlJobsToPdfFiles(jobs = []) {
  if (!Array.isArray(jobs) || jobs.length === 0) return;
  let printWin = null;
  let tempHtml = null;
  try {
    tempHtml = getPortableTempFile(
      `sheetbridge_print_${process.pid}_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      ".html"
    );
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
    lockDownHiddenWindow(printWin);

    const marginMap = { narrow: 0.3, normal: 0.5, wide: 0.78 };
    for (const job of jobs) {
      const options = job.options || {};
      await fs.promises.writeFile(tempHtml, String(job.html || ""), "utf8");
      await printWin.loadFile(tempHtml);

      const m = marginMap[options.margins] ?? 0.5;
      const useCssPageSize = options.preferCSSPageSize !== false;
      const pdfBuf = await printWin.webContents.printToPDF({
        printBackground: true,
        preferCSSPageSize: useCssPageSize,
        landscape: Boolean(options.landscape),
        pageSize: options.paperSize || "A4",
        margins: useCssPageSize ? { top: 0, bottom: 0, left: 0, right: 0 } : { top: m, bottom: m, left: m, right: m },
      });

      await fs.promises.writeFile(job.outPdfPath, pdfBuf);
    }
  } finally {
    if (printWin && !printWin.isDestroyed()) {
      printWin.close();
    }
    if (tempHtml && fs.existsSync(tempHtml)) {
      try {
        await fs.promises.unlink(tempHtml);
      } catch {
        // Ignore temp HTML cleanup failure
      }
    }
  }
}

async function renderHtmlToPdfFile(html, outPdfPath, options = {}) {
  await renderHtmlJobsToPdfFiles([{ html, outPdfPath, options }]);
}

ipcMain.handle("sheetbridge:print-html", async (_event, payload) => {
  let printWin = null;
  let tempHtml = null;
  try {
    tempHtml = getPortableTempFile(`sheetbridge_printview_${process.pid}_${Date.now()}`, ".html");
    await fs.promises.writeFile(tempHtml, String(payload?.html || ""), "utf8");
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
    lockDownHiddenWindow(printWin);
    await printWin.loadFile(tempHtml);
    const printed = await new Promise((resolve) => {
      printWin.webContents.print(
        { silent: false, printBackground: true, landscape: Boolean(payload?.landscape) },
        (success, failureReason) => {
          resolve({ printed: Boolean(success), error: success ? undefined : failureReason || "Print canceled" });
        }
      );
    });
    return printed;
  } catch (err) {
    return { printed: false, error: err && err.message ? err.message : "Print failed" };
  } finally {
    if (printWin && !printWin.isDestroyed()) {
      printWin.close();
    }
    if (tempHtml && fs.existsSync(tempHtml)) {
      try {
        await fs.promises.unlink(tempHtml);
      } catch {
        // Ignore cleanup failure
      }
    }
  }
});

ipcMain.handle("sheetbridge:export-pdf", async (_event, payload) => {
  try {
    const defaultName = sanitizeSafeFileName(payload?.fileName, ".pdf", "SheetBridge_Forms");
    const defaultPath = resolveInsideDir(getPortableDirs().exportsDir, defaultName);
    const saveRes = await dialog.showSaveDialog(mainWindow || undefined, {
      title: "Export Forms to PDF",
      defaultPath,
      filters: [{ name: "PDF Document", extensions: ["pdf"] }],
    });
    if (saveRes.canceled || !saveRes.filePath) {
      return { saved: false, canceled: true };
    }

    await renderHtmlToPdfFile(payload?.html, saveRes.filePath, {
      margins: payload?.margins,
      preferCSSPageSize: payload?.preferCSSPageSize,
      landscape: payload?.landscape,
      paperSize: payload?.paperSize,
    });
    try {
      shell.showItemInFolder(saveRes.filePath);
    } catch {
      // Ignore folder reveal errors
    }
    return { saved: true, filePath: saveRes.filePath };
  } catch (err) {
    return { saved: false, error: err && err.message ? err.message : "Failed to export PDF" };
  }
});

// ---------- Native Microsoft Excel Print-to-PDF (Windows only, optional) ----------

async function runPowerShell(script, extraEnv = {}, timeoutMs = 60000) {
  let tempPs1 = null;
  try {
    tempPs1 = getPortableTempFile(
      `sheetbridge_ps_${process.pid}_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      ".ps1"
    );
    await fs.promises.writeFile(tempPs1, "\uFEFF" + String(script || ""), "utf8");
    return await new Promise((resolve) => {
      execFile(
        "powershell.exe",
        ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", tempPs1],
        {
          env: { ...process.env, ...extraEnv },
          timeout: timeoutMs,
          windowsHide: true,
          maxBuffer: 4 * 1024 * 1024,
        },
        (err, stdout, stderr) => {
          const cleanOut = String(stdout || "").trim();
          const cleanErr = String(stderr || "").trim();
          const errLine = cleanErr
            .split(/\r?\n/)
            .map((l) => l.trim())
            .filter(Boolean)
            .slice(0, 3)
            .join(" ");
          resolve({
            ok: !err,
            stdout: cleanOut,
            stderr: errLine || cleanErr,
            error: err ? (errLine || cleanOut || "Microsoft Excel automation could not complete.") : undefined,
          });
        }
      );
    });
  } finally {
    if (tempPs1 && fs.existsSync(tempPs1)) {
      try {
        await fs.promises.unlink(tempPs1);
      } catch {
        // Ignore temp cleanup
      }
    }
  }
}

ipcMain.handle("sheetbridge:check-excel-available", async () => {
  if (process.platform !== "win32") {
    return { available: false, reason: "Windows only" };
  }
  const probe = await runPowerShell(
    [
      "if ([Type]::GetTypeFromProgID('Excel.Application') -ne $null -or (Test-Path 'Registry::HKEY_CLASSES_ROOT\\Excel.Application') -or (Test-Path 'Registry::HKEY_LOCAL_MACHINE\\SOFTWARE\\Classes\\Excel.Application')) {",
      "  Write-Output 'YES'",
      "} else {",
      "  Write-Output 'NO'",
      "}",
    ].join("\r\n"),
    {},
    8000
  );
  return { available: probe.ok && probe.stdout.includes("YES") };
});

ipcMain.handle("sheetbridge:open-in-excel", async (_event, payload) => {
  try {
    const safeName = sanitizeSafeFileName(payload?.fileName, ".xlsx", "SheetBridge_Filled");
    const targetPath = resolveInsideDir(getPortableDirs().exportsDir, safeName);
    await fs.promises.writeFile(targetPath, Buffer.from(payload?.data || []));
    const err = await shell.openPath(targetPath);
    if (err) return { opened: false, error: err };
    return { opened: true, filePath: targetPath };
  } catch (err) {
    return { opened: false, error: err && err.message ? err.message : "Could not open Excel file" };
  }
});

function runExcelPdfExportJobs(jobs, timeoutMs = 180000) {
  const psScript = [
    "$ErrorActionPreference = 'Stop'",
    "$jobs = @(ConvertFrom-Json -InputObject $env:SB_JOBS_JSON)",
    "$excel = $null",
    "$okCount = 0",
    "try {",
    "  $excel = New-Object -ComObject Excel.Application",
    "  try { $excel.Visible = $false } catch {}",
    "  try { $excel.DisplayAlerts = $false } catch {}",
    "  try { $excel.ScreenUpdating = $false } catch {}",
    "  try { $excel.EnableEvents = $false } catch {}",
    "  try { $excel.AskToUpdateLinks = $false } catch {}",
    "  foreach ($job in $jobs) {",
    "    $wb = $null",
    "    try {",
    "      $wb = $excel.Workbooks.Open($job.xlsx, 0, $true)",
    "      try { $wb.ForceFullCalculation = $true } catch {}",
    "      try { $excel.CalculateFullRebuild() } catch { try { $excel.Calculate() } catch {} }",
    "      $wanted = @()",
    "      if ($job.sheets) { $wanted = @($job.sheets) }",
    "      if ($wanted.Count -gt 0) {",
    "        $valid = @()",
    "        $validSet = @{}",
    "        foreach ($nm in $wanted) {",
    "          $targetName = [string]$nm",
    "          $matched = $null",
    "          try { $matched = $wb.Worksheets.Item($targetName) } catch {",
    "            foreach ($ws in $wb.Worksheets) {",
    "              if ($ws.Name -eq $targetName -or $ws.Name.Trim().ToLower() -eq $targetName.Trim().ToLower()) { $matched = $ws; break }",
    "            }",
    "          }",
    "          if ($matched -ne $null -and [int]$matched.Visible -eq -1) {",
    "            $mName = [string]$matched.Name",
    "            $key = $mName.ToLowerInvariant()",
    "            if (-not $validSet.ContainsKey($key)) {",
    "              $validSet[$key] = $true",
    "              $valid += $mName",
    "            }",
    "          }",
    "        }",
    "        if ($valid.Count -eq 1) {",
    "          $wb.Worksheets.Item($valid[0]).ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
    "        } elseif ($valid.Count -gt 1) {",
    "          if (-not $wb.ProtectStructure) {",
    "            foreach ($ws in $wb.Worksheets) {",
    "              $wsKey = ([string]$ws.Name).ToLowerInvariant()",
    "              if (-not $validSet.ContainsKey($wsKey)) {",
    "                try { if ([int]$ws.Visible -eq -1) { $ws.Visible = 0 } } catch {}",
    "              }",
    "            }",
    "            $wb.ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
    "          } else {",
    "            try {",
    "              $wb.Worksheets.Item([string[]]$valid).Select()",
    "              $wb.ActiveSheet.ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
    "            } catch {",
    "              $wb.ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
    "            }",
    "          }",
    "        } else {",
    "          $wb.ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
    "        }",
    "      } else {",
    "        $wb.ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
    "      }",
    "      $okCount++",
    "    } finally {",
    "      if ($wb -ne $null) {",
    "        try { $wb.Close($false) } catch {}",
    "        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch {}",
    "      }",
    "    }",
    "  }",
    "  Write-Output ('OK:' + $okCount)",
    "} catch {",
    "  $msg = $_.Exception.Message",
    "  [Console]::Error.WriteLine(('Excel COM error: ' + $msg))",
    "  exit 1",
    "} finally {",
    "  if ($excel -ne $null) {",
    "    try { $excel.Quit() } catch {}",
    "    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch {}",
    "  }",
    "  [GC]::Collect()",
    "  [GC]::WaitForPendingFinalizers()",
    "}",
  ].join("\r\n");

  return runPowerShell(psScript, { SB_JOBS_JSON: JSON.stringify(jobs) }, timeoutMs);
}

ipcMain.handle("sheetbridge:preview-pdf-native-excel", async (_event, payload) => {
  if (process.platform !== "win32") {
    return { ok: false, error: "Native Excel print preview is available on Windows desktop." };
  }

  const stamp = `${process.pid}_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
  const tempXlsx = getPortableTempFile(`sheetbridge_preview_${stamp}`, ".xlsx");
  const tempPdf = getPortableTempFile(`sheetbridge_preview_${stamp}`, ".pdf");
  try {
    const sheetNames = Array.isArray(payload?.sheetNames)
      ? payload.sheetNames.map((s) => String(s)).filter(Boolean)
      : [];

    await fs.promises.writeFile(tempXlsx, Buffer.from(payload?.data || []));
    const res = await runExcelPdfExportJobs(
      [{ xlsx: tempXlsx, pdf: tempPdf, sheets: sheetNames }],
      90000
    );

    if (!res.ok || !res.stdout.includes("OK:") || !fs.existsSync(tempPdf)) {
      return {
        ok: false,
        error: res.stderr || res.error || "Microsoft Excel could not render preview PDF.",
      };
    }

    const pdfBuf = await fs.promises.readFile(tempPdf);
    return { ok: true, pdfBytes: new Uint8Array(pdfBuf) };
  } catch (err) {
    return {
      ok: false,
      error: err && err.message ? err.message : "Native Excel preview failed",
    };
  } finally {
    for (const tmp of [tempXlsx, tempPdf]) {
      if (tmp && fs.existsSync(tmp)) {
        try {
          await fs.promises.unlink(tmp);
        } catch {
          // Ignore temp cleanup failure
        }
      }
    }
  }
});

ipcMain.handle("sheetbridge:export-pdf-native-excel", async (_event, payload) => {
  if (process.platform !== "win32") {
    return { saved: false, error: "Native Excel PDF export is available on Windows desktop." };
  }

  let tempXlsx = null;
  try {
    const defaultName = sanitizeSafeFileName(payload?.fileName, ".pdf", "SheetBridge_Forms");
    const defaultPath = resolveInsideDir(getPortableDirs().exportsDir, defaultName);
    let targetPdfPath = defaultPath;

    if (payload?.autoSaveInExportsDir) {
      if (fs.existsSync(targetPdfPath)) {
        const stem = defaultName.replace(/\.pdf$/i, "");
        const now = new Date();
        const stamp = `${String(now.getHours()).padStart(2, "0")}${String(now.getMinutes()).padStart(2, "0")}${String(now.getSeconds()).padStart(2, "0")}`;
        targetPdfPath = resolveInsideDir(getPortableDirs().exportsDir, `${stem}_${stamp}.pdf`);
      }
    } else {
      const saveRes = await dialog.showSaveDialog(mainWindow || undefined, {
        title: "Export PDF via Microsoft Excel (Native Layout)",
        defaultPath,
        filters: [{ name: "PDF Document", extensions: ["pdf"] }],
      });
      if (saveRes.canceled || !saveRes.filePath) {
        return { saved: false, canceled: true };
      }
      targetPdfPath = saveRes.filePath;
    }

    const sheetNames = Array.isArray(payload?.sheetNames)
      ? payload.sheetNames.map((s) => String(s)).filter(Boolean)
      : [];

    tempXlsx = getPortableTempFile(`sheetbridge_native_${process.pid}_${Date.now()}`, ".xlsx");
    await fs.promises.writeFile(tempXlsx, Buffer.from(payload?.data || []));

    const res = await runExcelPdfExportJobs(
      [{ xlsx: tempXlsx, pdf: targetPdfPath, sheets: sheetNames }],
      120000
    );

    if (!res.ok || !res.stdout.includes("OK:") || !fs.existsSync(targetPdfPath)) {
      return {
        saved: false,
        error: res.stderr || res.error || "Microsoft Excel could not export this PDF.",
      };
    }

    try {
      shell.showItemInFolder(targetPdfPath);
    } catch {
      // Ignore folder reveal errors
    }
    return { saved: true, filePath: targetPdfPath, engine: "excel" };
  } catch (err) {
    return { saved: false, error: err && err.message ? err.message : "Native Excel export failed" };
  } finally {
    if (tempXlsx && fs.existsSync(tempXlsx)) {
      try {
        await fs.promises.unlink(tempXlsx);
      } catch {
        // Ignore temp cleanup failure
      }
    }
  }
});

ipcMain.handle("sheetbridge:export-batch-pdfs-native-excel", async (_event, payload) => {
  if (process.platform !== "win32") {
    return { saved: false, error: "Batch native Excel PDF export is available on Windows desktop." };
  }

  const jobsInput = Array.isArray(payload?.jobs) ? payload.jobs : [];
  if (jobsInput.length === 0) {
    return { saved: false, error: "No packets provided for batch export." };
  }

  const tempFiles = [];
  try {
    const dirRes = await dialog.showOpenDialog(mainWindow || undefined, {
      title: "Select Folder for Batch Native Excel PDFs",
      defaultPath: getPortableDirs().exportsDir,
      properties: ["openDirectory", "createDirectory"],
    });
    if (dirRes.canceled || !dirRes.filePaths || dirRes.filePaths.length === 0) {
      return { saved: false, canceled: true };
    }

    const outDir = dirRes.filePaths[0];
    const saveCopies = Boolean(payload?.saveXlsxCopies);
    const jobs = [];

    for (let i = 0; i < jobsInput.length; i++) {
      const item = jobsInput[i] || {};
      const safePdfName = sanitizeSafeFileName(item.fileName, ".pdf", `SheetBridge_Packet_${i + 1}`);
      const safeXlsxName = sanitizeSafeFileName(
        item.xlsxFileName || safePdfName.replace(/\.pdf$/i, ".xlsx"),
        ".xlsx",
        `SheetBridge_Packet_${i + 1}`
      );
      const pdfPath = resolveInsideDir(outDir, safePdfName);
      const xlsxPath = saveCopies
        ? resolveInsideDir(outDir, safeXlsxName)
        : getPortableTempFile(`sheetbridge_batch_${process.pid}_${Date.now()}_${i}`, ".xlsx");

      await fs.promises.writeFile(xlsxPath, Buffer.from(item.data || []));
      if (!saveCopies) tempFiles.push(xlsxPath);

      const sheetNames = Array.isArray(item.sheetNames)
        ? item.sheetNames.map((s) => String(s)).filter(Boolean)
        : [];
      jobs.push({ xlsx: xlsxPath, pdf: pdfPath, sheets: sheetNames });
    }

    const res = await runExcelPdfExportJobs(jobs, 180000);

    if (!res.ok || !res.stdout.includes("OK:")) {
      return {
        saved: false,
        error: res.stderr || res.error || "Batch native Excel PDF export failed.",
      };
    }

    const match = res.stdout.match(/OK:(\d+)/);
    const exportedCount = match ? Number(match[1]) : jobs.length;
    if (exportedCount > 0) {
      await shell.openPath(outDir).catch(() => {});
    }
    return {
      saved: exportedCount > 0,
      count: exportedCount,
      folderPath: outDir,
      files: jobs.map((j) => j.pdf),
      engine: "excel",
    };
  } catch (err) {
    return { saved: false, error: err && err.message ? err.message : "Batch Excel export failed" };
  } finally {
    for (const f of tempFiles) {
      if (fs.existsSync(f)) {
        try {
          await fs.promises.unlink(f);
        } catch {
          // Ignore temp cleanup failure
        }
      }
    }
  }
});

ipcMain.handle("sheetbridge:export-full-packet-folder", async (_event, payload) => {
  try {
    const folderName = sanitizePacketSegment(payload?.folderName || "Customer_Packet", 76);
    const dirRes = await dialog.showOpenDialog(mainWindow || undefined, {
      title: `Choose Folder to Save Packet "${folderName}"`,
      defaultPath: getPortableDirs().exportsDir,
      properties: ["openDirectory", "createDirectory"],
    });
    if (dirRes.canceled || !dirRes.filePaths || dirRes.filePaths.length === 0) {
      return { saved: false, canceled: true };
    }

    const parentDir = path.resolve(dirRes.filePaths[0]);
    const packetDir = resolveInsideDir(parentDir, folderName);
    ensureDir(packetDir);

    const writtenFiles = [];
    const excelJobs = Array.isArray(payload?.jobs) ? payload.jobs : [];
    const htmlJobs = Array.isArray(payload?.htmlJobs) ? payload.htmlJobs : [];
    const useNativeExcel = Boolean(payload?.useNativeExcel) && process.platform === "win32";

    // Write every filled .xlsx inside the named subfolder first
    const nativeComJobs = [];
    for (let i = 0; i < excelJobs.length; i++) {
      const job = excelJobs[i] || {};
      const rawXlsxName = String(job.xlsxFileName || `Packet_${i + 1}.xlsx`);
      const xlsxName = rawXlsxName.toLowerCase().endsWith(".xlsx") ? rawXlsxName : `${rawXlsxName}.xlsx`;
      const xlsxPath = resolveInsideDir(packetDir, xlsxName);
      await fs.promises.writeFile(xlsxPath, Buffer.from(job.data || []));
      writtenFiles.push(xlsxPath);

      if (useNativeExcel && job.pdfFileName) {
        const rawPdfName = String(job.pdfFileName);
        const pdfName = rawPdfName.toLowerCase().endsWith(".pdf") ? rawPdfName : `${rawPdfName}.pdf`;
        const pdfPath = resolveInsideDir(packetDir, pdfName);
        const sheetNames = Array.isArray(job.sheetNames)
          ? job.sheetNames.map((s) => String(s)).filter(Boolean)
          : [];
        nativeComJobs.push({ xlsx: xlsxPath, pdf: pdfPath, sheets: sheetNames });
      }
    }

    let pdfEngine = "none";

    // Generate native Excel PDFs inside the exact same subfolder (1 shared Excel COM session)
    if (nativeComJobs.length > 0) {
      const res = await runExcelPdfExportJobs(nativeComJobs, 180000);

      if (!res.ok || !res.stdout.includes("OK:")) {
        return {
          saved: false,
          error: res.stderr || res.error || "Microsoft Excel could not export packet PDFs.",
        };
      }
      for (const j of nativeComJobs) {
        if (fs.existsSync(j.pdf)) writtenFiles.push(j.pdf);
      }
      pdfEngine = "excel";
    } else if (htmlJobs.length > 0) {
      // Vector HTML printToPDF fallback (uses temp .html file + 1 reused BrowserWindow)
      const batchPdfJobs = [];
      for (let i = 0; i < htmlJobs.length; i++) {
        const hj = htmlJobs[i] || {};
        const rawPdfName = String(hj.pdfFileName || `Packet_${i + 1}.pdf`);
        const pdfName = rawPdfName.toLowerCase().endsWith(".pdf") ? rawPdfName : `${rawPdfName}.pdf`;
        const pdfPath = resolveInsideDir(packetDir, pdfName);
        batchPdfJobs.push({
          html: hj.html,
          outPdfPath: pdfPath,
          options: {
            margins: hj.margins,
            preferCSSPageSize: hj.preferCSSPageSize,
            landscape: hj.landscape,
            paperSize: hj.paperSize,
          },
        });
      }
      await renderHtmlJobsToPdfFiles(batchPdfJobs);
      for (const bj of batchPdfJobs) {
        writtenFiles.push(bj.outPdfPath);
      }
      pdfEngine = "vector";
    }

    if (payload?.openFolderAfterExport !== false) {
      await shell.openPath(packetDir).catch(() => {});
    }

    return {
      saved: true,
      folderPath: packetDir,
      fileCount: writtenFiles.length,
      files: writtenFiles,
      engine: pdfEngine,
    };
  } catch (err) {
    return { saved: false, error: err && err.message ? err.message : "Full packet export failed." };
  }
});

