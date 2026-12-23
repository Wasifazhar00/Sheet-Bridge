import React, { useEffect, useRef, useState } from "react";
import {
  Check,
  Download,
  FolderOpen,
  HardDrive,
  Monitor,
  Upload,
} from "lucide-react";
import { useOnlineStatus } from "../hooks/useOnlineStatus";
import { usePWAInstall } from "../hooks/usePWAInstall";

interface PortableWindowsViewProps {
  templateCount: number;
  rowCount: number;
  rawLogCount: number;
  onExportBackup: () => void;
  onImportBackup: (file: File) => void;
}

export const PortableWindowsView: React.FC<PortableWindowsViewProps> = ({
  templateCount,
  rowCount,
  rawLogCount,
  onExportBackup,
  onImportBackup,
}) => {
  const isOnline = useOnlineStatus();
  const { isInstallable, isInstalled, install } = usePWAInstall();
  const importRef = useRef<HTMLInputElement>(null);
  const [swReady, setSwReady] = useState(false);
  const [isDraggingBackup, setIsDraggingBackup] = useState(false);
  const [portableDir, setPortableDir] = useState<{
    dataDir: string;
    isNextToExe: boolean;
  } | null>(null);
  const desktopApi =
    typeof window !== "undefined"
      ? (window as unknown as {
          sheetBridgeDesktop?: {
            isElectron?: boolean;
            getPortableInfo?: () => Promise<{
              dataDir: string;
              isNextToExe: boolean;
            }>;
            openDataFolder?: () => Promise<{ opened: boolean }>;
          };
        }).sheetBridgeDesktop
      : undefined;
  const isElectron = Boolean(desktopApi?.isElectron);

  useEffect(() => {
    if (isElectron) {
      setSwReady(true);
      desktopApi?.getPortableInfo?.().then((info) => {
        if (info?.dataDir) setPortableDir({ dataDir: info.dataDir, isNextToExe: info.isNextToExe });
      }).catch(() => {});
      return;
    }
    if ("serviceWorker" in navigator) {
      navigator.serviceWorker.getRegistration().then((reg) => {
        if (reg && (reg.active || reg.installing || reg.waiting)) {
          setSwReady(true);
        }
      });
    }
  }, [isElectron]);

  const downloadWindowsLauncher = () => {
    const appUrl = window.location.origin;
    const batContent = [
      "@echo off",
      "title SheetBridge Portable Launcher",
      `set "APP_URL=${appUrl}"`,
      "where msedge >nul 2>&1 && (",
      '  start "" msedge --app="%APP_URL%"',
      "  exit /b 0",
      ")",
      "where chrome >nul 2>&1 && (",
      '  start "" chrome --app="%APP_URL%"',
      "  exit /b 0",
      ")",
      'start "" "%APP_URL%"',
    ].join("\r\n");

    const blob = new Blob([batContent], { type: "text/plain;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "Launch-SheetBridge-Windows.bat";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  return (
    <div className="space-y-5 max-w-4xl">
      {/* Install as Windows Desktop App */}
      <div className="bg-white border border-[#E2E6EC] rounded-lg p-5">
        <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-4">
          <div className="flex items-start gap-3.5">
            <div className="w-10 h-10 rounded-md bg-[#ECFDF3] text-[#106C43] flex items-center justify-center shrink-0">
              <Monitor className="w-5 h-5" aria-hidden="true" />
            </div>
            <div>
              <h2 className="text-base font-semibold text-[#0F172A]">
                Install as a Windows desktop app
              </h2>
              <p className="mt-1 text-sm text-[#475569] leading-relaxed">
                SheetBridge runs as an offline-capable desktop app window on Windows 10 and 11 through Microsoft Edge or Google Chrome. All PDF reading, field extraction, and Excel file exports execute locally on your PC — no files are uploaded.
              </p>
            </div>
          </div>

          <div className="flex flex-col sm:flex-row gap-2 shrink-0">
            {isInstallable && !isInstalled && (
              <button
                type="button"
                onClick={install}
                className="inline-flex items-center justify-center gap-2 px-4 py-2 text-xs font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] transition-colors whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                Install App
              </button>
            )}
            <button
              type="button"
              onClick={downloadWindowsLauncher}
              className="inline-flex items-center justify-center gap-2 px-4 py-2 text-xs font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" aria-hidden="true" />
              Download .bat launcher
            </button>
          </div>
        </div>

        <div className="mt-5 pt-4 border-t border-[#ECEFF4] grid grid-cols-1 md:grid-cols-3 gap-4 text-xs text-[#475569]">
          <div>
            <p className="font-semibold text-[#0F172A]">1. Open in Edge or Chrome</p>
            <p className="mt-1 leading-relaxed">
              Visit this page once while connected so the offline PDF worker and spreadsheet engine cache locally.
            </p>
          </div>
          <div>
            <p className="font-semibold text-[#0F172A]">2. Install to Desktop / Taskbar</p>
            <p className="mt-1 leading-relaxed">
              Click <strong>Install App</strong> above, or use the browser menu → <strong>Apps</strong> → <strong>Install this site as an app</strong>.
            </p>
          </div>
          <div>
            <p className="font-semibold text-[#0F172A]">3. Run Offline Anytime</p>
            <p className="mt-1 leading-relaxed">
              Launch SheetBridge from your Start menu or desktop shortcut with Wi-Fi off to process flat PDFs into Excel.
            </p>
          </div>
        </div>
      </div>

      {/* Offline Readiness Summary */}
      <div className="bg-white border border-[#E2E6EC] rounded-lg p-5">
        <h3 className="text-sm font-semibold text-[#0F172A]">
          Local storage and offline readiness
        </h3>
        <div className="mt-4 grid grid-cols-2 md:grid-cols-4 gap-4 divide-y md:divide-y-0 md:divide-x divide-[#ECEFF4]">
          <div className="pt-2 md:pt-0">
            <p className="text-xs text-[#64748B]">Connection</p>
            <p className="mt-1 text-sm font-semibold text-[#0F172A]">
              {isOnline ? "Online" : "Offline"}
            </p>
          </div>
          <div className="pt-2 md:pt-0 md:pl-4">
            <p className="text-xs text-[#64748B]">Offline cache</p>
            <p className="mt-1 text-sm font-semibold text-[#0F172A] inline-flex items-center gap-1.5">
              {swReady && <Check className="w-3.5 h-3.5 text-[#16A34A]" aria-hidden="true" />}
              {isElectron ? "Bundled (Desktop)" : swReady ? "Ready" : "Preparing"}
            </p>
          </div>
          <div className="pt-2 md:pt-0 md:pl-4">
            <p className="text-xs text-[#64748B]">Saved templates</p>
            <p className="mt-1 text-sm font-semibold font-mono tabular-nums text-[#0F172A]">
              {templateCount}
            </p>
          </div>
          <div className="pt-2 md:pt-0 md:pl-4">
            <p className="text-xs text-[#64748B]">Stored sheet rows</p>
            <p className="mt-1 text-sm font-semibold font-mono tabular-nums text-[#0F172A]">
              {rowCount}
              <span className="ml-1.5 text-xs font-normal text-[#64748B]">
                ({rawLogCount} logs)
              </span>
            </p>
          </div>
        </div>
      </div>

      {/* Portable Data Folder (next to .exe) */}
      {isElectron && portableDir && (
        <div className="bg-white border border-[#E2E6EC] rounded-lg p-5">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
            <div className="flex items-start gap-3.5 min-w-0">
              <div className="w-10 h-10 rounded-md bg-[#ECFDF3] text-[#106C43] flex items-center justify-center shrink-0">
                <FolderOpen className="w-5 h-5" aria-hidden="true" />
              </div>
              <div className="min-w-0">
                <h3 className="text-sm font-semibold text-[#0F172A]">
                  Portable data folder {portableDir.isNextToExe ? "(next to .exe)" : "(user folder fallback)"}
                </h3>
                <p className="mt-1 text-xs font-mono text-[#334155] break-all">
                  {portableDir.dataDir}
                </p>
                <p className="mt-1 text-xs text-[#64748B]">
                  Stores your saved master Excel copy (<code className="font-mono">master/</code>), learned rules (<code className="font-mono">learning/</code>), backups (<code className="font-mono">backups/</code>), and exports (<code className="font-mono">exports/</code>). Move this folder together with the .exe to keep everything intact.
                </p>
              </div>
            </div>
            <button
              type="button"
              onClick={() => desktopApi?.openDataFolder?.()}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-[#106C43] bg-[#F2FBF6] border border-[#BBF7D0] rounded-md hover:bg-[#DCFCE7] transition-colors whitespace-nowrap shrink-0"
            >
              <FolderOpen className="w-3.5 h-3.5" aria-hidden="true" />
              Open folder
            </button>
          </div>
        </div>
      )}

      {/* Portable USB Backup (Drag & Drop supported) */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setIsDraggingBackup(true);
        }}
        onDragLeave={() => setIsDraggingBackup(false)}
        onDrop={(e) => {
          e.preventDefault();
          setIsDraggingBackup(false);
          const f = e.dataTransfer.files?.[0];
          if (f && f.name.toLowerCase().endsWith(".json")) {
            onImportBackup(f);
          }
        }}
        className={`bg-white border rounded-lg p-5 transition-colors ${
          isDraggingBackup ? "border-[#106C43] bg-[#F2FBF6]" : "border-[#E2E6EC]"
        }`}
      >
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div className="flex items-start gap-3.5">
            <div className="w-10 h-10 rounded-md bg-[#F1F5F9] text-[#334155] flex items-center justify-center shrink-0">
              <HardDrive className="w-5 h-5" aria-hidden="true" />
            </div>
            <div>
              <h3 className="text-sm font-semibold text-[#0F172A]">
                Portable backup bundle (.json)
              </h3>
              <p className="mt-1 text-xs text-[#475569] leading-relaxed">
                Drag &amp; drop a backup here or export one to move custom rules, learned mappings, activity history, and rows between PCs with SHA-256 verification.
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <input
              ref={importRef}
              type="file"
              accept="application/json,.json"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) {
                  onImportBackup(f);
                  e.target.value = "";
                }
              }}
            />
            <button
              type="button"
              onClick={() => importRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap"
            >
              <Upload className="w-3.5 h-3.5" aria-hidden="true" />
              Import backup
            </button>
            <button
              type="button"
              onClick={onExportBackup}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] transition-colors whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" aria-hidden="true" />
              Export backup
            </button>
          </div>
        </div>
      </div>

      {/* GitHub Actions Portable Windows .exe Build */}
      <div className="bg-white border border-[#E2E6EC] rounded-lg p-5 space-y-2.5">
        <h3 className="text-sm font-semibold text-[#0F172A]">
          Build single-file portable Windows .exe via GitHub Actions
        </h3>
        <p className="text-xs text-[#475569] leading-relaxed">
          This repository includes a ready-to-run Electron portable build configuration (<code className="font-mono bg-[#F1F5F9] px-1 py-0.5 rounded">electron/main.cjs</code>, <code className="font-mono bg-[#F1F5F9] px-1 py-0.5 rounded">electron-builder.yml</code>) and workflow (<code className="font-mono bg-[#F1F5F9] px-1 py-0.5 rounded">.github/workflows/build-windows-portable.yml</code>).
        </p>
        <ol className="text-xs text-[#475569] space-y-1 list-decimal list-inside leading-relaxed">
          <li>Push this project to your GitHub repository using the GitHub panel.</li>
          <li>Open <strong>Actions → Build Portable Windows App</strong> (runs automatically on push to <code className="font-mono">main</code> or manually).</li>
          <li>Download the <strong>SheetBridge-Windows-Portable</strong> artifact to get <code className="font-mono">SheetBridge-Portable-1.0.0-x64.exe</code>.</li>
        </ol>
      </div>

      {/* Keyboard Shortcuts Reference */}
      <div className="bg-white border border-[#E2E6EC] rounded-lg p-5">
        <h3 className="text-sm font-semibold text-[#0F172A]">
          Keyboard shortcuts for faster desk work
        </h3>
        <div className="mt-3 grid grid-cols-1 sm:grid-cols-2 gap-x-8 gap-y-2 text-xs">
          {[
            { keys: "Ctrl + 1 – 8", desc: "Switch between workspace screens" },
            { keys: "Ctrl + S", desc: "Export Master Sheet to Excel (.xlsx)" },
            { keys: "Ctrl + Enter", desc: "Approve current form in Extract view" },
            { keys: "Alt + ← / →", desc: "Previous / next PDF in batch queue" },
          ].map((item) => (
            <div key={item.keys} className="flex items-center justify-between gap-3 py-1.5 border-b border-[#F1F5F9]">
              <span className="text-[#475569]">{item.desc}</span>
              <kbd className="px-2 py-0.5 text-[11px] font-mono font-medium text-[#0F172A] bg-[#F1F5F9] border border-[#E2E6EC] rounded whitespace-nowrap">
                {item.keys}
              </kbd>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
};
