const { app, BrowserWindow, dialog, ipcMain, protocol, shell } = require("electron");
const { execFile } = require("child_process");
const fs = require("fs");
const os = require("os");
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

  const exeDir =
    process.env.PORTABLE_EXECUTABLE_DIR && fs.existsSync(process.env.PORTABLE_EXECUTABLE_DIR)
      ? process.env.PORTABLE_EXECUTABLE_DIR
      : app.isPackaged
      ? path.dirname(app.getPath("exe"))
      : process.cwd();

  const preferredRoot = path.join(exeDir, "SheetBridge-Data");
  let dataDir = preferredRoot;
  let isNextToExe = true;

  if (!isWritableDir(preferredRoot)) {
    // Fallback only if launched from a protected read-only location (e.g. Program Files)
    dataDir = path.join(app.getPath("userData"), "SheetBridge-Data");
    ensureDir(dataDir);
    isNextToExe = false;
  }

  cachedPortableDirs = {
    dataDir,
    masterDir: ensureDir(path.join(dataDir, "master")),
    learningDir: ensureDir(path.join(dataDir, "learning")),
    backupsDir: ensureDir(path.join(dataDir, "backups")),
    exportsDir: ensureDir(path.join(dataDir, "exports")),
    isNextToExe,
  };

  return cachedPortableDirs;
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

function getMasterFilePath(id) {
  const safeId = String(id || "workbook").replace(/[^a-zA-Z0-9._-]/g, "_");
  return path.join(getPortableDirs().masterDir, `${safeId}.xlsx`);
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

ipcMain.handle("sheetbridge:save-backup", async (_event, payload) => {
  try {
    const defaultName = String(
      payload?.fileName || `SheetBridge_Backup_${new Date().toISOString().slice(0, 10)}.json`
    ).replace(/[\\/:*?"<>|]/g, "_");
    const filePath = path.join(getPortableDirs().backupsDir, defaultName);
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
    const defaultName = String(payload?.fileName || "SheetBridge_Output.xlsx").replace(/[\\/:*?"<>|]/g, "_");
    const defaultPath = path.join(getPortableDirs().exportsDir, defaultName);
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
    const defaultPath = path.join(getPortableDirs().exportsDir, defaultName);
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
    const useCssPageSize = payload?.preferCSSPageSize !== false;
    const pdfBuf = await printWin.webContents.printToPDF({
      printBackground: true,
      preferCSSPageSize: useCssPageSize,
      landscape: Boolean(payload?.landscape),
      pageSize: payload?.paperSize || "A4",
      margins: useCssPageSize ? { top: 0, bottom: 0, left: 0, right: 0 } : { top: m, bottom: m, left: m, right: m },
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

// ---------- Native Microsoft Excel Print-to-PDF (Windows only, optional) ----------

function runPowerShell(script, extraEnv = {}, timeoutMs = 60000) {
  return new Promise((resolve) => {
    execFile(
      "powershell.exe",
      ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", script],
      {
        env: { ...process.env, ...extraEnv },
        timeout: timeoutMs,
        windowsHide: true,
        maxBuffer: 4 * 1024 * 1024,
      },
      (err, stdout, stderr) => {
        resolve({
          ok: !err,
          stdout: String(stdout || "").trim(),
          stderr: String(stderr || "").trim(),
          error: err ? err.message : undefined,
        });
      }
    );
  });
}

ipcMain.handle("sheetbridge:check-excel-available", async () => {
  if (process.platform !== "win32") {
    return { available: false, reason: "Windows only" };
  }
  const probe = await runPowerShell(
    "if (Test-Path 'Registry::HKEY_CLASSES_ROOT\\Excel.Application') { 'YES' } else { 'NO' }",
    {},
    8000
  );
  return { available: probe.ok && probe.stdout.includes("YES") };
});

ipcMain.handle("sheetbridge:open-in-excel", async (_event, payload) => {
  try {
    const safeName = String(payload?.fileName || "SheetBridge_Filled.xlsx").replace(/[\\/:*?"<>|]/g, "_");
    const targetPath = path.join(getPortableDirs().exportsDir, safeName);
    await fs.promises.writeFile(targetPath, Buffer.from(payload?.data || []));
    const err = await shell.openPath(targetPath);
    if (err) return { opened: false, error: err };
    return { opened: true, filePath: targetPath };
  } catch (err) {
    return { opened: false, error: err && err.message ? err.message : "Could not open Excel file" };
  }
});

ipcMain.handle("sheetbridge:export-pdf-native-excel", async (_event, payload) => {
  if (process.platform !== "win32") {
    return { saved: false, error: "Native Excel PDF export is available on Windows desktop." };
  }

  let tempXlsx = null;
  try {
    const defaultName = String(payload?.fileName || "SheetBridge_Forms.pdf").replace(/[\\/:*?"<>|]/g, "_");
    const defaultPath = path.join(getPortableDirs().exportsDir, defaultName);
    const saveRes = await dialog.showSaveDialog(mainWindow || undefined, {
      title: "Export PDF via Microsoft Excel (Native Layout)",
      defaultPath,
      filters: [{ name: "PDF Document", extensions: ["pdf"] }],
    });
    if (saveRes.canceled || !saveRes.filePath) {
      return { saved: false, canceled: true };
    }

    const sheetNames = Array.isArray(payload?.sheetNames)
      ? payload.sheetNames.map((s) => String(s)).filter(Boolean)
      : [];

    tempXlsx = path.join(os.tmpdir(), `sheetbridge_native_${process.pid}_${Date.now()}.xlsx`);
    await fs.promises.writeFile(tempXlsx, Buffer.from(payload?.data || []));

    const psScript = [
      "$ErrorActionPreference = 'Stop'",
      "$excel = $null",
      "$wb = $null",
      "try {",
      "  $excel = New-Object -ComObject Excel.Application",
      "  $excel.Visible = $false",
      "  $excel.DisplayAlerts = $false",
      "  $excel.ScreenUpdating = $false",
      "  $wb = $excel.Workbooks.Open($env:SB_XLSX, $false, $true)",
      "  $excel.CalculateFullRebuild()",
      "  $wanted = @()",
      "  if ($env:SB_SHEETS_JSON) { $wanted = @(ConvertFrom-Json -InputObject $env:SB_SHEETS_JSON) }",
      "  if ($wanted.Count -gt 0) {",
      "    $valid = @()",
      "    foreach ($nm in $wanted) {",
      "      try { $null = $wb.Sheets.Item($nm); $valid += $nm } catch {}",
      "    }",
      "    if ($valid.Count -eq 1) {",
      "      $wb.Sheets.Item($valid[0]).ExportAsFixedFormat(0, $env:SB_PDF, 0, $true, $false)",
      "    } elseif ($valid.Count -gt 1) {",
      "      $wb.Sheets.Item($valid).Select()",
      "      $wb.ActiveSheet.ExportAsFixedFormat(0, $env:SB_PDF, 0, $true, $false)",
      "    } else {",
      "      $wb.ExportAsFixedFormat(0, $env:SB_PDF, 0, $true, $false)",
      "    }",
      "  } else {",
      "    $wb.ExportAsFixedFormat(0, $env:SB_PDF, 0, $true, $false)",
      "  }",
      "  Write-Output 'OK'",
      "} finally {",
      "  if ($wb -ne $null) { try { $wb.Close($false) } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }",
      "  if ($excel -ne $null) { try { $excel.Quit() } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }",
      "  [GC]::Collect()",
      "  [GC]::WaitForPendingFinalizers()",
      "}",
    ].join("; ");

    const res = await runPowerShell(
      psScript,
      {
        SB_XLSX: tempXlsx,
        SB_PDF: saveRes.filePath,
        SB_SHEETS_JSON: JSON.stringify(sheetNames),
      },
      120000
    );

    if (!res.ok || !res.stdout.includes("OK") || !fs.existsSync(saveRes.filePath)) {
      return {
        saved: false,
        error: res.stderr || res.error || "Microsoft Excel could not export this PDF.",
      };
    }

    return { saved: true, filePath: saveRes.filePath, engine: "excel" };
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
      const safePdfName = String(item.fileName || `SheetBridge_Packet_${i + 1}.pdf`).replace(/[\\/:*?"<>|]/g, "_");
      const safeXlsxName = String(item.xlsxFileName || safePdfName.replace(/\.pdf$/i, ".xlsx")).replace(/[\\/:*?"<>|]/g, "_");
      const pdfPath = path.join(outDir, safePdfName.toLowerCase().endsWith(".pdf") ? safePdfName : `${safePdfName}.pdf`);
      const xlsxPath = saveCopies
        ? path.join(outDir, safeXlsxName.toLowerCase().endsWith(".xlsx") ? safeXlsxName : `${safeXlsxName}.xlsx`)
        : path.join(os.tmpdir(), `sheetbridge_batch_${process.pid}_${Date.now()}_${i}.xlsx`);

      await fs.promises.writeFile(xlsxPath, Buffer.from(item.data || []));
      if (!saveCopies) tempFiles.push(xlsxPath);

      const sheetNames = Array.isArray(item.sheetNames)
        ? item.sheetNames.map((s) => String(s)).filter(Boolean)
        : [];
      jobs.push({ xlsx: xlsxPath, pdf: pdfPath, sheets: sheetNames });
    }

    const psScript = [
      "$ErrorActionPreference = 'Stop'",
      "$jobs = @(ConvertFrom-Json -InputObject $env:SB_JOBS_JSON)",
      "$excel = $null",
      "$okCount = 0",
      "try {",
      "  $excel = New-Object -ComObject Excel.Application",
      "  $excel.Visible = $false",
      "  $excel.DisplayAlerts = $false",
      "  $excel.ScreenUpdating = $false",
      "  foreach ($job in $jobs) {",
      "    $wb = $null",
      "    try {",
      "      $wb = $excel.Workbooks.Open($job.xlsx, $false, $true)",
      "      $excel.CalculateFullRebuild()",
      "      $wanted = @()",
      "      if ($job.sheets) { $wanted = @($job.sheets) }",
      "      if ($wanted.Count -gt 0) {",
      "        $valid = @()",
      "        foreach ($nm in $wanted) {",
      "          try { $null = $wb.Sheets.Item($nm); $valid += $nm } catch {}",
      "        }",
      "        if ($valid.Count -eq 1) {",
      "          $wb.Sheets.Item($valid[0]).ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
      "        } elseif ($valid.Count -gt 1) {",
      "          $wb.Sheets.Item($valid).Select()",
      "          $wb.ActiveSheet.ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
      "        } else {",
      "          $wb.ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
      "        }",
      "      } else {",
      "        $wb.ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
      "      }",
      "      $okCount++",
      "    } finally {",
      "      if ($wb -ne $null) { try { $wb.Close($false) } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }",
      "    }",
      "  }",
      "  Write-Output (\"OK:\" + $okCount)",
      "} finally {",
      "  if ($excel -ne $null) { try { $excel.Quit() } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }",
      "  [GC]::Collect()",
      "  [GC]::WaitForPendingFinalizers()",
      "}",
    ].join("; ");

    const res = await runPowerShell(
      psScript,
      { SB_JOBS_JSON: JSON.stringify(jobs) },
      180000
    );

    if (!res.ok || !res.stdout.includes("OK:")) {
      return {
        saved: false,
        error: res.stderr || res.error || "Batch native Excel PDF export failed.",
      };
    }

    const match = res.stdout.match(/OK:(\d+)/);
    const exportedCount = match ? Number(match[1]) : jobs.length;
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

function sanitizePacketSegment(raw, maxLen = 72) {
  const cleaned = String(raw || "")
    .replace(/\.\.+/g, "_")
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[. ]+$/g, "");
  return cleaned.slice(0, maxLen).replace(/[. ]+$/g, "") || "Packet";
}

function resolveInsideDir(baseDir, fileName) {
  const safeName = sanitizePacketSegment(fileName, 120);
  const fullPath = path.resolve(baseDir, safeName);
  const baseWithSep = path.resolve(baseDir) + path.sep;
  if (!fullPath.startsWith(baseWithSep)) {
    throw new Error("Invalid output file path.");
  }
  return fullPath;
}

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
      const psScript = [
        "$ErrorActionPreference = 'Stop'",
        "$jobs = @(ConvertFrom-Json -InputObject $env:SB_JOBS_JSON)",
        "$excel = $null",
        "$okCount = 0",
        "try {",
        "  $excel = New-Object -ComObject Excel.Application",
        "  $excel.Visible = $false",
        "  $excel.DisplayAlerts = $false",
        "  $excel.ScreenUpdating = $false",
        "  foreach ($job in $jobs) {",
        "    $wb = $null",
        "    try {",
        "      $wb = $excel.Workbooks.Open($job.xlsx, $false, $true)",
        "      $excel.CalculateFullRebuild()",
        "      $wanted = @()",
        "      if ($job.sheets) { $wanted = @($job.sheets) }",
        "      if ($wanted.Count -gt 0) {",
        "        $valid = @()",
        "        foreach ($nm in $wanted) {",
        "          try { $null = $wb.Sheets.Item($nm); $valid += $nm } catch {}",
        "        }",
        "        if ($valid.Count -eq 1) {",
        "          $wb.Sheets.Item($valid[0]).ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
        "        } elseif ($valid.Count -gt 1) {",
        "          $wb.Sheets.Item($valid).Select()",
        "          $wb.ActiveSheet.ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
        "        } else {",
        "          $wb.ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
        "        }",
        "      } else {",
        "        $wb.ExportAsFixedFormat(0, $job.pdf, 0, $true, $false)",
        "      }",
        "      $okCount++",
        "    } finally {",
        "      if ($wb -ne $null) { try { $wb.Close($false) } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }",
        "    }",
        "  }",
        "  Write-Output (\"OK:\" + $okCount)",
        "} finally {",
        "  if ($excel -ne $null) { try { $excel.Quit() } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }",
        "  [GC]::Collect()",
        "  [GC]::WaitForPendingFinalizers()",
        "}",
      ].join("; ");

      const res = await runPowerShell(
        psScript,
        { SB_JOBS_JSON: JSON.stringify(nativeComJobs) },
        180000
      );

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
      // Vector HTML printToPDF fallback when Excel is not installed or on non-Windows desktop
      for (let i = 0; i < htmlJobs.length; i++) {
        const hj = htmlJobs[i] || {};
        const rawPdfName = String(hj.pdfFileName || `Packet_${i + 1}.pdf`);
        const pdfName = rawPdfName.toLowerCase().endsWith(".pdf") ? rawPdfName : `${rawPdfName}.pdf`;
        const pdfPath = resolveInsideDir(packetDir, pdfName);
        let printWin = null;
        try {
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
          const dataUrl = `data:text/html;charset=utf-8,${encodeURIComponent(String(hj.html || ""))}`;
          await printWin.loadURL(dataUrl);
          const marginMap = { narrow: 0.3, normal: 0.5, wide: 0.78 };
          const m = marginMap[hj.margins] ?? 0.5;
          const useCssPageSize = hj.preferCSSPageSize !== false;
          const pdfBuf = await printWin.webContents.printToPDF({
            printBackground: true,
            preferCSSPageSize: useCssPageSize,
            landscape: Boolean(hj.landscape),
            pageSize: hj.paperSize || "A4",
            margins: useCssPageSize ? { top: 0, bottom: 0, left: 0, right: 0 } : { top: m, bottom: m, left: m, right: m },
          });
          await fs.promises.writeFile(pdfPath, pdfBuf);
          writtenFiles.push(pdfPath);
        } finally {
          if (printWin && !printWin.isDestroyed()) {
            printWin.close();
          }
        }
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

