import type { ActivityAction, ActivityLogEntry } from "../types";

const STORAGE_KEY = "sheetbridge_activity_log_v1";
const MAX_ENTRIES = 250;

export function loadActivityLog(): ActivityLogEntry[] {
  // Always start with clean activity log on launch for customer privacy
  try {
    localStorage.removeItem(STORAGE_KEY);
  } catch {
    // Ignore storage quota issues
  }
  return [];
}

export function saveActivityLog(entries: ActivityLogEntry[]): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(entries.slice(0, MAX_ENTRIES)));
  } catch {
    // Ignore storage quota issues
  }
}

export function appendActivity(
  existing: ActivityLogEntry[],
  action: ActivityAction,
  summary: string,
  target?: string
): ActivityLogEntry[] {
  const entry: ActivityLogEntry = {
    id: `act-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    timestamp: new Date().toISOString(),
    action,
    summary,
    target,
  };
  return [entry, ...existing].slice(0, MAX_ENTRIES);
}
