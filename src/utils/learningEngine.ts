import type { FormKeyValuePair, LearnedRule } from "../types";
import { normalizeForMatching } from "./urduText";

const STORAGE_KEY = "sheetbridge_learned_rules_v1";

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
