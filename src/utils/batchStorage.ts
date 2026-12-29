import type { BatchQueueItem } from "../types";

const STORAGE_KEY = "sheetbridge_batch_history_v1";
const MAX_SAVED_BATCH_ITEMS = 120;

/**
 * Strips heavy in-memory PDF buffers & parsed line arrays so past customer snapshots
 * stay tiny and reload reliably across restarts for re-opening, editing, and re-printing.
 */
export function dehydrateBatchItems(items: BatchQueueItem[]): BatchQueueItem[] {
  return items.slice(0, MAX_SAVED_BATCH_ITEMS).map((item) => ({
    ...item,
    pdfDoc: undefined,
    extraction: undefined,
  }));
}

export function loadBatchItems(): BatchQueueItem[] {
  // Always start with empty batch queue on application launch for customer privacy
  try {
    localStorage.removeItem(STORAGE_KEY);
  } catch {
    // Ignore storage errors
  }
  return [];
}

export function saveBatchItems(_items: BatchQueueItem[]): void {
  // Keep batch customer history strictly in memory for privacy
  try {
    localStorage.removeItem(STORAGE_KEY);
  } catch {
    // Ignore storage errors gracefully
  }
}
