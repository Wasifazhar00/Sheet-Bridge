import type {
  ExtractionResult,
  ParsedPdfDocument,
  SavedBoxLayoutProfile,
  SavedBoxLayoutRect,
} from "../types";

const STORAGE_KEY = "sheetbridge_box_layouts_v1";

const STOP_WORDS = new Set([
  "the",
  "and",
  "for",
  "with",
  "from",
  "this",
  "that",
  "page",
  "date",
  "name",
  "form",
  "number",
  "copy",
  "yes",
  "not",
  "are",
  "has",
  "have",
  "will",
  "per",
  "all",
  "any",
]);

function normalizeKeywordText(text: string): string {
  return text
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

export function extractLayoutKeywords(doc: ParsedPdfDocument): string[] {
  const firstPageLines = doc.lines
    .filter((l) => l.page === 1)
    .slice(0, 18)
    .map((l) => l.text);

  const counts = new Map<string, number>();
  for (const line of firstPageLines) {
    const clean = normalizeKeywordText(line);
    for (const token of clean.split(" ")) {
      if (token.length < 4 || STOP_WORDS.has(token) || /^\d+$/.test(token)) continue;
      counts.set(token, (counts.get(token) || 0) + 1);
    }
  }
  return [...counts.entries()]
    .sort((a, b) => b[1] - a[1] || b[0].length - a[0].length)
    .slice(0, 10)
    .map(([w]) => w);
}

export function loadBoxLayoutProfiles(): SavedBoxLayoutProfile[] {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export function saveBoxLayoutProfiles(profiles: SavedBoxLayoutProfile[]): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(profiles));
  } catch {
    // Ignore storage quota issues
  }
}

export function findMatchingBoxLayout(
  doc: ParsedPdfDocument,
  profiles: SavedBoxLayoutProfile[]
): SavedBoxLayoutProfile | null {
  if (profiles.length === 0) return null;
  const docKeywords = new Set(extractLayoutKeywords(doc));
  let best: SavedBoxLayoutProfile | null = null;
  let bestScore = 0;

  for (const profile of profiles) {
    if (profile.pageCount !== doc.pageCount || profile.boxes.length === 0) continue;
    let overlap = 0;
    for (const kw of profile.keywords) {
      if (docKeywords.has(kw)) overlap += 1;
    }
    const minNeeded = profile.keywords.length <= 2 ? 1 : 2;
    if (overlap >= minNeeded) {
      const score = overlap / Math.max(1, profile.keywords.length);
      if (score > bestScore) {
        bestScore = score;
        best = profile;
      }
    }
  }
  return best;
}

export function extractTextInsideNormalizedBox(
  doc: ParsedPdfDocument,
  page: number,
  normX: number,
  normY: number,
  normW: number,
  normH: number
): string {
  const minX = normX;
  const maxX = normX + normW;
  const minY = normY;
  const maxY = normY + normH;
  const dim = doc.pageDimensions?.[page] || { width: 612, height: 792 };
  const safeW = dim.width || 612;
  const safeH = dim.height || 792;

  const hits: { x: number; y: number; text: string }[] = [];
  for (const line of doc.lines) {
    if (line.page !== page) continue;
    if (line.tokens && line.tokens.length > 0) {
      for (const tok of line.tokens) {
        const cx = (tok.x + Math.max(2, tok.width) * 0.5) / safeW;
        const cy = 1 - (tok.y + Math.max(2, tok.height || 8) * 0.5) / safeH;
        if (cx >= minX && cx <= maxX && cy >= minY && cy <= maxY) {
          hits.push({ x: cx, y: cy, text: tok.text.trim() });
        }
      }
    } else {
      const cx = line.x / safeW;
      const cy = 1 - line.y / safeH;
      if (cx >= minX && cx <= maxX && cy >= minY && cy <= maxY) {
        hits.push({ x: cx, y: cy, text: line.text.trim() });
      }
    }
  }

  if (hits.length === 0) return "";
  hits.sort((a, b) => (Math.abs(a.y - b.y) > 0.015 ? a.y - b.y : a.x - b.x));
  return hits
    .map((h) => h.text)
    .filter(Boolean)
    .join(" ")
    .replace(/\s+/g, " ")
    .trim();
}

export function upsertBoxRectIntoProfile(
  profiles: SavedBoxLayoutProfile[],
  doc: ParsedPdfDocument,
  rect: SavedBoxLayoutRect,
  preferredName?: string
): { profiles: SavedBoxLayoutProfile[]; savedProfile: SavedBoxLayoutProfile } {
  const existing = findMatchingBoxLayout(doc, profiles);
  const now = new Date().toISOString();

  if (existing) {
    const nextBoxes = [
      ...existing.boxes.filter((b) => b.fieldKey !== rect.fieldKey),
      rect,
    ];
    const updated: SavedBoxLayoutProfile = {
      ...existing,
      name: preferredName?.trim() || existing.name,
      boxes: nextBoxes,
      updatedAt: now,
    };
    return {
      profiles: profiles.map((p) => (p.id === existing.id ? updated : p)),
      savedProfile: updated,
    };
  }

  const baseName =
    preferredName?.trim() ||
    `${doc.fileName.replace(/\.pdf$/i, "").replace(/[_-]+/g, " ").trim().slice(0, 32)} (${doc.pageCount}p)`;
  const created: SavedBoxLayoutProfile = {
    id: `boxprof-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    name: baseName,
    pageCount: doc.pageCount,
    keywords: extractLayoutKeywords(doc),
    boxes: [rect],
    createdAt: now,
    updatedAt: now,
    useCount: 0,
  };
  return {
    profiles: [created, ...profiles],
    savedProfile: created,
  };
}

export function applyBoxLayoutToExtraction(
  doc: ParsedPdfDocument,
  extraction: ExtractionResult,
  profile: SavedBoxLayoutProfile
): { extraction: ExtractionResult; filledCount: number } {
  let filledCount = 0;
  const boxMap = new Map(profile.boxes.map((b) => [b.fieldKey, b]));
  const nextRowValues = { ...extraction.rowValues };

  const nextFields = extraction.fields.map((field) => {
    const box = boxMap.get(field.key);
    if (!box) return field;
    // Do not overwrite already filled manual or learned values
    if (field.value.trim() && (field.source === "manual" || field.source === "learned")) {
      return field;
    }
    const captured = extractTextInsideNormalizedBox(
      doc,
      box.page,
      box.normX,
      box.normY,
      box.normW,
      box.normH
    );
    if (!captured) return field;
    filledCount += 1;
    nextRowValues[field.key] = captured;
    return {
      ...field,
      value: captured,
      source: "learned" as const,
      page: box.page,
      normX: box.normX,
      normY: box.normY,
      normW: box.normW,
      normH: box.normH,
      confidence: 94,
      aiReason: `Matched saved box layout "${profile.name}"`,
    };
  });

  if (filledCount === 0) {
    return { extraction, filledCount: 0 };
  }
  return {
    extraction: {
      ...extraction,
      fields: nextFields,
      rowValues: nextRowValues,
    },
    filledCount,
  };
}

export function deleteBoxLayoutProfile(
  profiles: SavedBoxLayoutProfile[],
  id: string
): SavedBoxLayoutProfile[] {
  return profiles.filter((p) => p.id !== id);
}
