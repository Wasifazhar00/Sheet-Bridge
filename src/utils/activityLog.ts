import type { ActivityAction, ActivityLogEntry } from "../types";

const STORAGE_KEY = "sheetbridge_activity_log_v1";
const MAX_ENTRIES = 250;

export function loadActivityLog(): ActivityLogEntry[] {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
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
