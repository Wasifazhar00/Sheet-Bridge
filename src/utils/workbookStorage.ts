import type { WorkbookProfile } from "../types";

const DB_NAME = "sheetbridge_workbooks_db";
const DB_VERSION = 1;
const STORE_NAME = "buffers";
const PROFILES_KEY = "sheetbridge_workbook_profiles_v1";
const ACTIVE_ID_KEY = "sheetbridge_active_workbook_id_v1";

function openWorkbookDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error("IndexedDB unavailable"));
  });
}

interface ElectronVaultApi {
  isElectron?: boolean;
  saveWorkingCopy?: (payload: {
    id: string;
    fileName: string;
    data: Uint8Array;
  }) => Promise<{ saved: boolean; filePath?: string; error?: string }>;
  readWorkingCopy?: (id: string) => Promise<Uint8Array | number[] | null>;
  deleteWorkingCopy?: (id: string) => Promise<boolean>;
}

export interface SaveWorkingCopyResult {
  originalSha256: string;
  workingCopyPath?: string;
  workingCopyStorage: "desktop-vault" | "browser-vault";
}

function getDesktopVaultApi(): ElectronVaultApi | undefined {
  if (typeof window === "undefined") return undefined;
  return (window as unknown as { sheetBridgeDesktop?: ElectronVaultApi }).sheetBridgeDesktop;
}

export async function computeBufferSha256(buffer: ArrayBuffer): Promise<string> {
  try {
    if (typeof crypto !== "undefined" && crypto.subtle) {
      const digest = await crypto.subtle.digest("SHA-256", buffer.slice(0));
      return Array.from(new Uint8Array(digest))
        .map((b) => b.toString(16).padStart(2, "0"))
        .join("");
    }
  } catch {
    // Fallback below for constrained non-secure contexts
  }
  const view = new Uint8Array(buffer);
  let h1 = 0x811c9dc5;
  let h2 = 0x01000193;
  for (let i = 0; i < view.length; i++) {
    h1 ^= view[i];
    h1 = Math.imul(h1, 0x01000193) >>> 0;
    h2 ^= view[view.length - 1 - i];
    h2 = Math.imul(h2, 0x85ebca6b) >>> 0;
  }
  return `${h1.toString(16).padStart(8, "0")}${h2.toString(16).padStart(8, "0")}`;
}

export async function saveWorkbookBuffer(
  id: string,
  buffer: ArrayBuffer,
  fileName?: string
): Promise<SaveWorkingCopyResult> {
  const copy = buffer.slice(0);
  const originalSha256 = await computeBufferSha256(copy);

  let workingCopyPath: string | undefined;
  let workingCopyStorage: "desktop-vault" | "browser-vault" = "browser-vault";

  const desktop = getDesktopVaultApi();
  if (desktop?.isElectron && typeof desktop.saveWorkingCopy === "function") {
    try {
      const res = await desktop.saveWorkingCopy({
        id,
        fileName: fileName || `${id}.xlsx`,
        data: new Uint8Array(copy),
      });
      if (res?.saved) {
        workingCopyPath = res.filePath;
        workingCopyStorage = "desktop-vault";
      }
    } catch {
      // Fall back cleanly to browser IndexedDB vault
    }
  }

  const db = await openWorkbookDb();
  await new Promise<void>((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readwrite");
    tx.objectStore(STORE_NAME).put(copy, id);
    tx.oncomplete = () => {
      db.close();
      resolve();
    };
    tx.onerror = () => {
      db.close();
      reject(tx.error || new Error("Failed to save workbook offline"));
    };
  });

  return {
    originalSha256,
    workingCopyPath,
    workingCopyStorage,
  };
}

export async function loadWorkbookBuffer(id: string): Promise<ArrayBuffer | null> {
  const desktop = getDesktopVaultApi();
  if (desktop?.isElectron && typeof desktop.readWorkingCopy === "function") {
    try {
      const bytes = await desktop.readWorkingCopy(id);
      if (bytes && bytes.length > 0) {
        const u8 = new Uint8Array(bytes);
        const copy = new Uint8Array(u8.byteLength);
        copy.set(u8);
        return copy.buffer;
      }
    } catch {
      // Fall back to IndexedDB
    }
  }

  const db = await openWorkbookDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readonly");
    const req = tx.objectStore(STORE_NAME).get(id);
    req.onsuccess = () => {
      db.close();
      const val = req.result;
      if (val instanceof ArrayBuffer) {
        resolve(val.slice(0));
      } else {
        resolve(null);
      }
    };
    req.onerror = () => {
      db.close();
      reject(req.error || new Error("Failed to read workbook from offline storage"));
    };
  });
}

export async function deleteWorkbookBuffer(id: string): Promise<void> {
  const desktop = getDesktopVaultApi();
  if (desktop?.isElectron && typeof desktop.deleteWorkingCopy === "function") {
    try {
      await desktop.deleteWorkingCopy(id);
    } catch {
      // Continue deleting IndexedDB copy
    }
  }

  const db = await openWorkbookDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readwrite");
    tx.objectStore(STORE_NAME).delete(id);
    tx.oncomplete = () => {
      db.close();
      resolve();
    };
    tx.onerror = () => {
      db.close();
      reject(tx.error || new Error("Failed to remove workbook"));
    };
  });
}

export function loadWorkbookProfiles(): WorkbookProfile[] {
  try {
    const raw = localStorage.getItem(PROFILES_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export function saveWorkbookProfiles(profiles: WorkbookProfile[]): void {
  try {
    localStorage.setItem(PROFILES_KEY, JSON.stringify(profiles));
  } catch {
    // Gracefully ignore storage quota issues
  }
}

export function loadActiveWorkbookId(): string | null {
  try {
    return localStorage.getItem(ACTIVE_ID_KEY);
  } catch {
    return null;
  }
}

export function saveActiveWorkbookId(id: string | null): void {
  try {
    if (id) localStorage.setItem(ACTIVE_ID_KEY, id);
    else localStorage.removeItem(ACTIVE_ID_KEY);
  } catch {
    // Ignore
  }
}

const CLEAN_START_FLAG_KEY = "sheetbridge_clean_start_v2";
const WORKSPACE_STORAGE_KEYS = [
  PROFILES_KEY,
  ACTIVE_ID_KEY,
  "sheetbridge_rows_v1",
  "sheetbridge_rawlogs_v1",
  "sheetbridge_batch_history_v1",
  "sheetbridge_activity_log_v1",
  "sheetbridge_box_layouts_v1",
  "sheetbridge_learned_rules_v1",
  "sheetbridge_auto_learn_candidates_v1",
  "sheetbridge_custom_synonyms_v1",
  "sheetbridge_brain_memory_v1",
  "sheetbridge_packet_overrides_v1",
];

function wipeIndexedDbWorkbooks(): Promise<void> {
  return new Promise((resolve) => {
    try {
      const req = indexedDB.deleteDatabase(DB_NAME);
      req.onsuccess = () => resolve();
      req.onerror = () => resolve();
      req.onblocked = () => resolve();
    } catch {
      resolve();
    }
  });
}

/**
 * Completely removes all previously saved Excel workbooks, rows, batch history,
 * learned mappings, and cached buffers so the app starts 100% fresh for new uploads.
 */
export async function clearAllSavedWorkspaceData(existingProfileIds: string[] = []): Promise<void> {
  const ids = new Set<string>(existingProfileIds);
  try {
    const rawProfiles = localStorage.getItem(PROFILES_KEY);
    if (rawProfiles) {
      const parsed = JSON.parse(rawProfiles);
      if (Array.isArray(parsed)) {
        for (const p of parsed) {
          if (p && typeof p.id === "string") ids.add(p.id);
        }
      }
    }
  } catch {
    // Ignore malformed saved profiles
  }

  const desktop = getDesktopVaultApi();
  if (desktop?.isElectron && typeof desktop.deleteWorkingCopy === "function") {
    for (const id of ids) {
      try {
        await desktop.deleteWorkingCopy(id);
      } catch {
        // Continue clearing remaining copies
      }
    }
  }

  try {
    for (const key of WORKSPACE_STORAGE_KEYS) {
      localStorage.removeItem(key);
    }
    localStorage.setItem(CLEAN_START_FLAG_KEY, "1");
  } catch {
    // Ignore storage access errors
  }

  await wipeIndexedDbWorkbooks();
}

/**
 * Runs once on upgrade so stale/cached workbooks from earlier versions are purged
 * and the app opens clean with no pre-loaded Excel sheets or example rows.
 * Subsequent fresh uploads persist normally.
 */
export function runOneTimeCleanStartIfNeeded(): boolean {
  try {
    if (localStorage.getItem(CLEAN_START_FLAG_KEY) === "1") return false;
    const rawProfiles = localStorage.getItem(PROFILES_KEY);
    const ids: string[] = [];
    if (rawProfiles) {
      try {
        const parsed = JSON.parse(rawProfiles);
        if (Array.isArray(parsed)) {
          for (const p of parsed) {
            if (p && typeof p.id === "string") ids.push(p.id);
          }
        }
      } catch {
        // Ignore
      }
    }
    for (const key of WORKSPACE_STORAGE_KEYS) {
      localStorage.removeItem(key);
    }
    localStorage.setItem(CLEAN_START_FLAG_KEY, "1");
    void wipeIndexedDbWorkbooks();
    const desktop = getDesktopVaultApi();
    if (desktop?.isElectron && typeof desktop.deleteWorkingCopy === "function") {
      for (const id of ids) {
        void desktop.deleteWorkingCopy(id).catch(() => {});
      }
    }
    return true;
  } catch {
    return false;
  }
}

