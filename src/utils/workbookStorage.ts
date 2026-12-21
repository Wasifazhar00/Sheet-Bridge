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

export async function saveWorkbookBuffer(id: string, buffer: ArrayBuffer): Promise<void> {
  const db = await openWorkbookDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readwrite");
    tx.objectStore(STORE_NAME).put(buffer.slice(0), id);
    tx.oncomplete = () => {
      db.close();
      resolve();
    };
    tx.onerror = () => {
      db.close();
      reject(tx.error || new Error("Failed to save workbook offline"));
    };
  });
}

export async function loadWorkbookBuffer(id: string): Promise<ArrayBuffer | null> {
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
