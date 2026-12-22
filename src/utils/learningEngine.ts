import type { AutoLearnCandidate, FormKeyValuePair, LearnedRule } from "../types";
import { normalizeForMatching } from "./urduText";

const STORAGE_KEY = "sheetbridge_learned_rules_v1";
const AUTO_LEARN_KEY = "sheetbridge_auto_learn_candidates_v1";

export function loadLearnedRules(): LearnedRule[] {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export function saveLearnedRules(rules: LearnedRule[]): void {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(rules));
  } catch {
    // Ignore quota errors gracefully
  }
}

export function loadAutoLearnCandidates(): AutoLearnCandidate[] {
  try {
    const raw = localStorage.getItem(AUTO_LEARN_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export function saveAutoLearnCandidates(candidates: AutoLearnCandidate[]): void {
  try {
    localStorage.setItem(AUTO_LEARN_KEY, JSON.stringify(candidates));
  } catch {
    // Ignore quota errors gracefully
  }
}

/**
 * Matches a taught LearnedRule against the structured FormKeyValuePairs of a new PDF.
 * Prefers exact source label + section + occurrence, then label + occurrence,
 * and finally falls back to page + normalized (x, y) coordinate proximity for fixed layouts.
 */
export function matchLearnedRuleToPair(
  rule: LearnedRule,
  pairs: FormKeyValuePair[]
): FormKeyValuePair | null {
  const targetLabel = normalizeForMatching(rule.sourceLabel);
  const targetSection = normalizeForMatching(rule.section);

  if (targetLabel) {
    // 1. Exact label + section + occurrence
    if (targetSection && rule.occurrence) {
      const hit = pairs.find(
        (p) =>
          normalizeForMatching(p.label) === targetLabel &&
          normalizeForMatching(p.section) === targetSection &&
          p.occurrence === rule.occurrence
      );
      if (hit) return hit;
    }

    // 2. Exact label + section
    if (targetSection) {
      const hit = pairs.find(
        (p) =>
          normalizeForMatching(p.label) === targetLabel &&
          normalizeForMatching(p.section) === targetSection
      );
      if (hit) return hit;
    }

    // 3. Exact label + occurrence
    if (rule.occurrence) {
      const hit = pairs.find(
        (p) =>
          normalizeForMatching(p.label) === targetLabel &&
          p.occurrence === rule.occurrence
      );
      if (hit) return hit;
    }

    // 4. Exact label anywhere
    const exactLabel = pairs.find(
      (p) => normalizeForMatching(p.label) === targetLabel
    );
    if (exactLabel) return exactLabel;
  }

  // 5. Coordinate-zone fallback for fixed-layout forms where label wording changes
  if (
    typeof rule.page === "number" &&
    typeof rule.normX === "number" &&
    typeof rule.normY === "number"
  ) {
    let closest: FormKeyValuePair | null = null;
    let bestDist = 0.045; // Within ~4.5% of page dimensions
    for (const p of pairs) {
      if (p.page !== rule.page) continue;
      const dx = p.normX - rule.normX;
      const dy = p.normY - rule.normY;
      const dist = Math.hypot(dx, dy);
      if (dist < bestDist) {
        bestDist = dist;
        closest = p;
      }
    }
    if (closest) return closest;
  }

  return null;
}

/**
 * Adds or updates a learned rule for (templateId, fieldKey) so SheetBridge
 * remembers the user's correction permanently on subsequent PDF extractions.
 */
export function upsertLearnedRule(
  existing: LearnedRule[],
  next: Omit<LearnedRule, "id" | "createdAt" | "useCount">
): LearnedRule[] {
  const idx = existing.findIndex(
    (r) => r.templateId === next.templateId && r.fieldKey === next.fieldKey
  );
  const now = new Date().toISOString();
  if (idx >= 0) {
    const updated = [...existing];
    updated[idx] = {
      ...updated[idx],
      ...next,
      createdAt: now,
    };
    return updated;
  }
  return [
    {
      ...next,
      id: `lr-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      createdAt: now,
      useCount: 0,
    },
    ...existing,
  ];
}

export interface AutoLearnCorrectionParams {
  templateId: string;
  fieldKey: string;
  fieldLabel: string;
  sourceLabel: string;
  section?: string;
  occurrence?: number;
  page?: number;
  normX?: number;
  normY?: number;
  value: string;
}

/**
 * Tracks operator corrections tied to a PDF source label. Once the same
 * (templateId, fieldKey, normalized sourceLabel) correction is confirmed 2+ times,
 * automatically promotes it to a persistent LearnedRule and returns the anchor label
 * so the active SheetTemplate can learn it for Tier-1 matching as well.
 */
export function recordAutoLearnCorrection(
  candidates: AutoLearnCandidate[],
  existingRules: LearnedRule[],
  params: AutoLearnCorrectionParams,
  immediateSingleEdit = true
): {
  candidates: AutoLearnCandidate[];
  rules: LearnedRule[];
  promoted: boolean;
  cleanAnchor?: string;
} {
  const cleanLabel = params.sourceLabel.replace(/\s+/g, " ").trim();
  const normLabel = normalizeForMatching(cleanLabel);
  if (!normLabel || normLabel.length < 2) {
    return { candidates, rules: existingRules, promoted: false };
  }

  const key = `${params.templateId}::${params.fieldKey}::${normLabel}`;
  const idx = candidates.findIndex((c) => c.key === key);
  const prev = idx >= 0 ? candidates[idx] : null;
  const nextCount = (prev?.count ?? 0) + 1;
  const threshold = immediateSingleEdit ? 1 : 2;
  const shouldPromote = nextCount >= threshold && !prev?.promoted;

  const updatedCandidate: AutoLearnCandidate = {
    key,
    templateId: params.templateId,
    fieldKey: params.fieldKey,
    fieldLabel: params.fieldLabel,
    sourceLabel: cleanLabel,
    section: params.section || "",
    count: nextCount,
    lastValue: params.value,
    promoted: Boolean(prev?.promoted || shouldPromote),
  };

  const nextCandidates =
    idx >= 0
      ? candidates.map((c, i) => (i === idx ? updatedCandidate : c))
      : [updatedCandidate, ...candidates].slice(0, 200);

  if (!shouldPromote) {
    return { candidates: nextCandidates, rules: existingRules, promoted: false };
  }

  const nextRules = upsertLearnedRule(existingRules, {
    templateId: params.templateId,
    fieldKey: ruleSafeKey(params.fieldKey),
    fieldLabel: params.fieldLabel,
    sourceLabel: cleanLabel,
    section: params.section || "",
    occurrence: params.occurrence,
    page: params.page,
    normX: params.normX,
    normY: params.normY,
    sampleValue: params.value,
  });

  return {
    candidates: nextCandidates,
    rules: nextRules,
    promoted: true,
    cleanAnchor: cleanLabel,
  };
}

function ruleSafeKey(k: string): string {
  return k.trim();
}

/**
 * Reverse Value Discovery: when an operator manually types a value without
 * clicking on the PDF canvas, checks whether that exact value already exists
 * beside a PDF label in pairs or lines so SheetBridge can immediately learn the
 * PDF label as a custom synonym.
 */
export function discoverSynonymFromPdfValue(
  typedValue: string,
  pairs: FormKeyValuePair[],
  lines: { text: string; page: number }[] = []
): {
  sourceLabel: string;
  section?: string;
  occurrence?: number;
  page?: number;
  normX?: number;
  normY?: number;
  normW?: number;
  normH?: number;
} | null {
  const cleanVal = normalizeForMatching(typedValue).replace(/\s+/g, " ").trim();
  if (!cleanVal || cleanVal.length < 3) return null;

  for (const p of pairs) {
    const pv = normalizeForMatching(p.value).replace(/\s+/g, " ").trim();
    if (!pv) continue;
    if (pv === cleanVal || (cleanVal.length >= 5 && pv.includes(cleanVal))) {
      const lbl = p.label.replace(/[:?]+$/g, "").trim();
      if (lbl.length >= 2 && lbl.length <= 60) {
        return {
          sourceLabel: lbl,
          section: p.section,
          occurrence: p.occurrence,
          page: p.page,
          normX: p.normX,
          normY: p.normY,
          normW: p.normW,
          normH: p.normH,
        };
      }
    }
  }

  for (const l of lines) {
    const colonIdx = l.text.indexOf(":");
    if (colonIdx <= 1 || colonIdx > 55) continue;
    const rawLabel = l.text.slice(0, colonIdx).trim();
    const rawVal = l.text.slice(colonIdx + 1).trim();
    const nv = normalizeForMatching(rawVal).replace(/\s+/g, " ").trim();
    if (nv && (nv === cleanVal || (cleanVal.length >= 5 && nv.includes(cleanVal)))) {
      if (rawLabel.length >= 2 && rawLabel.length <= 55) {
        return { sourceLabel: rawLabel, page: l.page };
      }
    }
  }

  return null;
}

