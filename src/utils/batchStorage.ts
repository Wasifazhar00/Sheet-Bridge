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
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(
      (x): x is BatchQueueItem =>
        x &&
        typeof x === "object" &&
        typeof x.id === "string" &&
        typeof x.fileName === "string" &&
        x.extractedValues &&
        typeof x.extractedValues === "object"
    );
  } catch {
    return [];
  }
}

export function saveBatchItems(items: BatchQueueItem[]): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(dehydrateBatchItems(items)));
  } catch {
    // Ignore quota errors gracefully
  }
}
