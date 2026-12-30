import type {
  AiMiniToolsConfig,
  CustomSynonymEntry,
  ExtractedFieldValue,
  ExtractionResult,
  FieldRule,
  FieldType,
  FormKeyValuePair,
  LearnedRule,
  MasterRow,
  MatchSource,
  ParsedPdfDocument,
  PdfLine,
  RowFieldDiff,
  SheetTemplate,
} from "../types";
import { matchLearnedRuleToPair } from "./learningEngine";
import {
  enrichPreviewSuggestions,
  FIELD_ALIASES,
  offlineSmartExtract,
} from "./offlineAi";
import {
  DEFAULT_AI_TOOLS_CONFIG,
  explainFieldToLabel,
} from "./semanticBrain";
import {
  cleanBilingualEdge,
  hasUrdu,
  normalizeForMatching,
  normalizeUrduText,
} from "./urduText";
import {
  BARE_OCCUPATION_RE,
  cleanAddressText,
  isPairAllowedForRule,
  isPresentAddressLine1Label,
  isPresentAddressLine2Label,
  parseFlexibleDate,
  splitAddressIntoTwoLines,
  splitBranchCodeAndName,
  UNDERTAKING_BOILERPLATE_RE,
} from "./validation";
import { compareExcelAndPdfValues } from "./valueComparison";
export { isPairAllowedForRule };

const DATE_REGEX =
  /\b(\d{4}[-\/. ]\d{1,2}[-\/. ]\d{1,2}|\d{1,2}[-\/. ]\d{1,2}[-\/. ]\d{2,4}|\d{1,2}[-\/.,\s]+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?[-\/,.\s]+\d{2,4}|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?[-\/,.\s]+\d{1,2}[-\/,.\s]+\d{2,4}|[\d۰-۹]{1,2}\s+(?:جنوری|فروری|مارچ|اپریل|مئی|جون|جولائی|اگست|ستمبر|اکتوبر|نومبر|دسمبر)\s+[\d۰-۹]{2,4})\b/i;

const CURRENCY_REGEX =
  /(?:USD|EUR|GBP|CAD|AUD|INR|PKR|Rs\.?|روپے|AED|SAR|SGD|JPY|CHF|[$€£¥₹])?\s*(-?\d{1,3}(?:,\d{3})*(?:\.\d{1,2})?|-?\d+(?:\.\d{1,2})?)/;

const EMAIL_REGEX = /\b([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})\b/;
const PHONE_REGEX = /(\+?\d[\d\s().\-]{7,}\d)/;
const CNIC_REGEX = /\b\d{5}-\d{7}-\d\b/;
const NUMBER_REGEX = /(-?\d{1,3}(?:,\d{3})*(?:\.\d+)?|-?\d+(?:\.\d+)?)/;

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function cleanValueByType(raw: string, type: FieldType): string {
  const normalized = cleanBilingualEdge(normalizeUrduText(raw));
  if (!normalized) return "";

  if (type === "currency") {
    const match = normalized.match(CURRENCY_REGEX);
    if (match) return match[1].replace(/,/g, "");
    return normalized;
  }

  if (type === "number") {
    const match = normalized.match(NUMBER_REGEX);
    return match ? match[1].replace(/,/g, "") : normalized;
  }

  if (type === "date") {
    if (/^(life\s*time|lifetime|n\/?a\s*-?\s*lifetime)$/i.test(normalized)) return "LIFETIME";
    const match = normalized.match(DATE_REGEX);
    return match ? match[1] : normalized;
  }

  if (type === "email") {
    const match = normalized.match(EMAIL_REGEX);
    return match ? match[1] : normalized;
  }

  if (type === "phone") {
    const match = normalized.match(PHONE_REGEX);
    if (match && !CNIC_REGEX.test(match[1])) return match[1].trim();
    return normalized;
  }

  return normalized;
}

/**
 * Offline Mini AI token-level label similarity scorer (0..100).
 */
function scoreLabelSimilarity(pdfLabel: string, anchor: string): number {
  const a = normalizeForMatching(pdfLabel).replace(/[:?]/g, "").trim();
  const b = normalizeForMatching(anchor).replace(/[:?]/g, "").trim();
  if (!a || !b) return 0;
  if (a === b) return 100;
  if (a.includes(b) && b.length >= 4) {
    return Math.round(70 + (b.length / a.length) * 24);
  }
  if (b.includes(a) && a.length >= 4) {
    return Math.round(62 + (a.length / b.length) * 22);
  }

  const aTokens = new Set(a.split(/\s+/).filter((t) => t.length >= 2));
  const bTokens = new Set(b.split(/\s+/).filter((t) => t.length >= 2));
  if (aTokens.size === 0 || bTokens.size === 0) return 0;

  let overlap = 0;
  for (const tok of bTokens) {
    if (aTokens.has(tok)) overlap += 1;
  }
  if (overlap === 0) return 0;
  const jaccard = overlap / Math.max(aTokens.size, bTokens.size);
  return Math.round(jaccard * 78);
}

/**
 * Value-type plausibility bonus so the offline Mini AI prefers values that actually match
 * the column's expected format (e.g., CNIC vs name, IBAN vs account number, date vs text).
 */
function scoreValuePlausibility(value: string, rule: FieldRule): number {
  const v = value.trim();
  if (!v) return 0;

  if (rule.type === "date" && DATE_REGEX.test(v)) return 14;
  if (rule.type === "email" && EMAIL_REGEX.test(v)) return 16;
  if (rule.type === "phone" && PHONE_REGEX.test(v) && !CNIC_REGEX.test(v)) return 14;
  if ((rule.key.includes("cnic") || rule.key.includes("identity")) && CNIC_REGEX.test(v)) return 18;
  if (rule.type === "currency" && /\d/.test(v)) return 8;
  if (rule.type === "number" && /^\d[\d,.\s]*$/.test(v)) return 8;
  return 2;
}

const SS_CARD_EXCLUSIVE_KEYS = new Set([
  "account_opening_officer",
  "specimen_signature",
  "ss_card_mechanism",
  "ss_card_provided",
]);

const FORBIDDEN_DESIGNATION_VALUES =
  /^(single|joint|either\s*or\s*survivor|eos|married|divorced|widowed|current\s*account|saving\s*account|savings?\s*account|yes|no|male|female|muslim|christian|non-?muslim|placed\s+a\s+thumb.*|i\s+am\s+myself.*|n\/?a|none|nil|-+)$/i;

const BANK_SUPPORT_EMAIL_RE =
  /(?:complaints?|helpdesk|support|info|noreply|no-reply|customercare|feedback|careers?|service|hr|alert|nbp\.com\.pk|hbl\.com|ubldigital\.com|mcb\.com\.pk|abl\.com|meezanbank\.com|bankalfalah\.com)/i;

function isSignatureCardSection(section: string): boolean {
  return /SIGNATURE\s+CARD/i.test(section || "");
}

/**
 * Tier 2: Offline Semantic & Spatial Form/Table Pair Matcher.
 * Handles 2-column & 4-column tables, acronyms/synonyms, custom user synonyms,
 * repeated labels (Present vs Permanent City), section context, SS Card deduplication, and keeps blanks blank.
 */
function trySmartTableMatch(
  rule: FieldRule,
  pairs: FormKeyValuePair[],
  customSynonyms: CustomSynonymEntry[] = [],
  matchingMode: AiMiniToolsConfig["matchingMode"] = "balanced",
  excludedPairIds?: Set<string>,
  precomputedAnchors?: string[],
  precomputedHasNonSigCardMatch?: boolean
): (ExtractedFieldValue & { matchedPairId?: string }) | null {
  if (pairs.length === 0) return null;

  const candidateAnchors =
    precomputedAnchors ??
    [...new Set([rule.label, ...rule.anchors, ...(FIELD_ALIASES[rule.key] ?? [])])]
      .map((a) => a.trim())
      .filter(Boolean);

  const minSemThreshold = matchingMode === "strict" ? 76 : matchingMode === "broad" ? 64 : 68;
  let bestPair: FormKeyValuePair | null = null;
  let bestScore = 0;
  let bestReason = "";

  // Prefer earlier non-Signature-Card information pages when any non-SS-card match exists
  const hasNonSigCardMatch =
    precomputedHasNonSigCardMatch ?? pairs.some((p) => !isSignatureCardSection(p.section));

  for (const pair of pairs) {
    if (pair.id && excludedPairIds?.has(pair.id)) continue;
    if (!isPairAllowedForRule(rule.key, pair.label, pair.value, pair.section, rule.label)) continue;
    const sem = explainFieldToLabel(
      rule.key,
      rule.label,
      candidateAnchors,
      pair.label,
      customSynonyms,
      matchingMode
    );
    let labelScore = sem.score;
    let labelReason = sem.reason;

    if (labelScore < minSemThreshold) {
      for (const anchor of candidateAnchors) {
        const s = scoreLabelSimilarity(pair.label, anchor);
        if (s > labelScore) {
          labelScore = s;
          labelReason = `Table label · "${pair.label}" ↔ "${anchor}"`;
        }
      }
    }
    if (labelScore < minSemThreshold) continue;

    let totalScore = labelScore;
    // Strongly deprioritize repeated fields on Specimen Signature Card so earlier information pages always win
    if (hasNonSigCardMatch && isSignatureCardSection(pair.section) && !SS_CARD_EXCLUSIVE_KEYS.has(rule.key)) {
      totalScore -= 30;
    }

    // Section disambiguation bonus / penalty (e.g. NEXT OF KIN vs CUSTOMER INFORMATION)
    if (rule.sectionHint) {
      const targetSec = normalizeForMatching(rule.sectionHint);
      const pairSec = normalizeForMatching(pair.section);
      if (pairSec === targetSec || pairSec.includes(targetSec)) {
        totalScore += 28;
      } else {
        totalScore -= 18;
      }
    }

    // Occurrence disambiguation for repeated labels (1 = Present City, 2 = Permanent City)
    if (rule.occurrenceHint) {
      if (pair.occurrence === rule.occurrenceHint) {
        totalScore += 24;
      } else {
        totalScore -= 20;
      }
    }

    if (pair.value) {
      totalScore += scoreValuePlausibility(pair.value, rule);
    }

    // Small affinity tie-breaker when PDF label shares words directly with rule.label (e.g. Excel column header)
    const ruleTokens = normalizeForMatching(rule.label).split(/\s+/).filter((t) => t.length >= 3);
    const pairNormStr = normalizeForMatching(pair.label);
    if (ruleTokens.length > 0 && pairNormStr) {
      let directOverlap = 0;
      for (const rt of ruleTokens) {
        if (pairNormStr.includes(rt)) directOverlap += 1;
      }
      totalScore += Math.min(8, directOverlap * 3);
    }

    if (totalScore > bestScore) {
      bestScore = totalScore;
      bestPair = pair;
      bestReason = labelReason;
    }
  }

  if (!bestPair || bestScore < 70) return null;

  const value = bestPair.value ? cleanValueByType(bestPair.value, rule.type) : "";
  const conf = value ? Math.min(99, Math.max(62, Math.round(bestScore * 0.85))) : 0;

  return {
    fieldId: rule.id,
    key: rule.key,
    label: rule.label,
    type: rule.type,
    value,
    source: value ? "smart-table" : "missing",
    matchedLine: `${bestPair.label}: ${bestPair.value || "(blank)"}`,
    sourceLabel: bestPair.label,
    section: bestPair.section,
    occurrence: bestPair.occurrence,
    page: bestPair.page,
    normX: bestPair.normX,
    normY: bestPair.normY,
    normW: bestPair.normW,
    normH: bestPair.normH,
    confidence: conf,
    aiReason: value
      ? `${bestReason || `Matched "${bestPair.label}"`} · p.${bestPair.page} · ${conf}%`
      : `PDF label "${bestPair.label}" is blank on p.${bestPair.page}`,
    matchedPairId: bestPair.id,
  };
}

function findAnchorInLine(
  lineText: string,
  anchor: string
): { value: string; source: MatchSource } | null {
  const normLine = normalizeUrduText(lineText);
  const matchLine = normalizeForMatching(lineText);
  const matchAnchor = normalizeForMatching(anchor);
  if (!matchAnchor) return null;

  if (matchAnchor === "total" && /sub[\s-]*total/.test(matchLine)) {
    return null;
  }

  const isUrduAnchor = hasUrdu(matchAnchor);

  if (isUrduAnchor) {
    const sepRe = new RegExp(
      `(?:^|[\\s|])${escapeRegExp(matchAnchor)}\\s*(?:[:\\-#=۔]|\\s{2,})\\s*(.+)$`
    );
    const fwd = matchLine.match(sepRe);
    if (fwd && fwd[1]) {
      const colonIdx = normLine.indexOf(":");
      const candidate =
        colonIdx >= 0 &&
        normLine.slice(colonIdx + 1).trim().length > 0 &&
        normalizeForMatching(normLine.slice(0, colonIdx)).includes(matchAnchor)
          ? normLine.slice(colonIdx + 1).trim()
          : fwd[1].trim();
      const firstSeg = candidate.split(/\s{3,}/)[0]?.trim() || candidate;
      if (firstSeg) return { value: firstSeg, source: "anchor-inline" };
    }

    const revRe = new RegExp(
      `^(.+?)\\s*(?:[:\\-#=۔]|\\s{2,})\\s*${escapeRegExp(matchAnchor)}(?:[\\s|]|$)`
    );
    const rev = matchLine.match(revRe);
    if (rev && rev[1]) {
      const colonIdx = normLine.lastIndexOf(":");
      const candidate =
        colonIdx > 0 &&
        normalizeForMatching(normLine.slice(colonIdx + 1)).includes(matchAnchor)
          ? normLine.slice(0, colonIdx).trim()
          : rev[1].trim();
      const lastSeg = candidate.split(/\s{3,}/).pop()?.trim() || candidate;
      if (lastSeg) return { value: lastSeg, source: "anchor-rtl" };
    }

    const startsRe = new RegExp(`^${escapeRegExp(matchAnchor)}\\s+(.+)$`);
    const startsMatch = matchLine.match(startsRe);
    if (startsMatch && startsMatch[1] && startsMatch[1].length <= 80) {
      return { value: startsMatch[1].trim(), source: "anchor-inline" };
    }
    return null;
  }

  const cleanAnchor = normalizeUrduText(anchor);
  if (!cleanAnchor) return null;
  const boundaryPrefix = matchAnchor === "total" ? "(?<!sub\\s?)(?<!sub-)" : "";
  const inlineRe = new RegExp(
    `${boundaryPrefix}(?<![A-Za-z0-9_])${escapeRegExp(cleanAnchor)}(?![A-Za-z0-9_])\\s*(?:[:\\-#=]|\\s{2,})\\s*(.+)$`,
    "i"
  );
  const inlineMatch = normLine.match(inlineRe);
  if (inlineMatch && inlineMatch[1]) {
    const afterAnchor = inlineMatch[1].trim();
    const firstSegment = afterAnchor.split(/\s{3,}/)[0]?.trim() || afterAnchor;
    if (firstSegment) return { value: firstSegment, source: "anchor-inline" };
  }

  return null;
}

function isExactAnchorLabel(lineText: string, anchor: string): boolean {
  const matchLine = normalizeForMatching(lineText).replace(/[:\-#=۔]+$/, "").trim();
  const matchAnchor = normalizeForMatching(anchor);
  return Boolean(matchAnchor) && matchLine === matchAnchor;
}

function looksLikeAnotherFormLabel(lineText: string, allKnownAnchors: Set<string>): boolean {
  const norm = normalizeForMatching(lineText).replace(/[:\-#=۔?*]+$/g, "").trim();
  if (!norm) return true;
  if (allKnownAnchors.has(norm)) return true;
  if (/^[A-Za-z][A-Za-z0-9\s/&().\-]{1,42}:\s*$/.test(lineText.trim())) return true;
  if (/^[\u0600-\u06FF][\u0600-\u06FF0-9\s/&().\-]{1,42}[:۔]\s*$/.test(lineText.trim())) return true;
  return false;
}

function tryRegexRule(rule: FieldRule, fullText: string, candidates: PdfLine[]): ExtractedFieldValue | null {
  if (!rule.regex || !rule.regex.trim()) return null;
  try {
    const re = new RegExp(rule.regex, "iu");
    for (const line of candidates) {
      const m = line.text.match(re);
      if (m) {
        const candidate = (m[1] ?? m[0] ?? "").trim();
        const cleaned = cleanValueByType(candidate, rule.type);
        if (cleaned) {
          return {
            fieldId: rule.id,
            key: rule.key,
            label: rule.label,
            type: rule.type,
            value: cleaned,
            source: "regex",
            matchedLine: line.text,
            page: line.page,
            column: line.column,
            confidence: 92,
          };
        }
      }
    }
    const fullMatch = fullText.match(re);
    if (fullMatch) {
      const candidate = (fullMatch[1] ?? fullMatch[0] ?? "").trim();
      const cleaned = cleanValueByType(candidate, rule.type);
      if (cleaned) {
        return {
          fieldId: rule.id,
          key: rule.key,
          label: rule.label,
          type: rule.type,
          value: cleaned,
          source: "regex",
          matchedLine: fullMatch[0],
          confidence: 88,
        };
      }
    }
  } catch {
    // Ignore invalid user regex gracefully
  }
  return null;
}

function tryAnchorMatch(
  rule: FieldRule,
  candidates: PdfLine[],
  allKnownAnchors: Set<string>
): ExtractedFieldValue | null {
  if (!rule.anchors.length) return null;

  const sortedAnchors = [...rule.anchors]
    .map((a) => a.trim())
    .filter(Boolean)
    .sort((a, b) => b.length - a.length);

  for (const anchor of sortedAnchors) {
    for (let i = 0; i < candidates.length; i++) {
      const line = candidates[i];
      const hit = findAnchorInLine(line.text, anchor);
      if (hit) {
        const cleaned = cleanValueByType(hit.value, rule.type);
        const lineLabelPrefix = line.text.split(/[:\-=]/)[0]?.trim() || anchor;
        if (
          cleaned &&
          !looksLikeAnotherFormLabel(cleaned, allKnownAnchors) &&
          isPairAllowedForRule(rule.key, lineLabelPrefix, cleaned, "", rule.label)
        ) {
          return {
            fieldId: rule.id,
            key: rule.key,
            label: rule.label,
            type: rule.type,
            value: cleaned,
            source: hit.source,
            matchedLine: line.text,
            sourceLabel: anchor,
            page: line.page,
            column: line.column,
            normX: line.tokens[0] ? Math.round((line.tokens[0].x / 612) * 1000) / 1000 : undefined,
            normY: Math.round((1 - line.y / 792) * 1000) / 1000,
            normW: 0.35,
            normH: 0.025,
            confidence: 84,
          };
        }
      }

      if (isExactAnchorLabel(line.text, anchor)) {
        for (let j = i + 1; j < candidates.length && j <= i + 2; j++) {
          const nextLine = candidates[j];
          if (nextLine.page !== line.page) break;
          if (line.column !== "full" && nextLine.column !== "full" && nextLine.column !== line.column) {
            continue;
          }
          // Stop before consuming another form label below a blank field
          if (looksLikeAnotherFormLabel(nextLine.text, allKnownAnchors)) {
            break;
          }
          const cleaned = cleanValueByType(nextLine.text, rule.type);
          if (cleaned && isPairAllowedForRule(rule.key, line.text, cleaned, "", rule.label)) {
            return {
              fieldId: rule.id,
              key: rule.key,
              label: rule.label,
              type: rule.type,
              value: cleaned,
              source: "anchor-below",
              matchedLine: `${line.text} → ${nextLine.text}`,
              sourceLabel: anchor,
              page: nextLine.page,
              column: nextLine.column,
              normX: nextLine.tokens[0] ? Math.round((nextLine.tokens[0].x / 612) * 1000) / 1000 : undefined,
              normY: Math.round((1 - nextLine.y / 792) * 1000) / 1000,
              normW: 0.35,
              normH: 0.025,
              confidence: 72,
            };
          }
        }
      }
    }
  }

  return null;
}

function tryHeuristicMatch(rule: FieldRule, lines: PdfLine[]): ExtractedFieldValue | null {
  // Strictly limit blind pattern heuristics to globally unambiguous customer Email format
  // (excluding bank/support/noreply addresses) so blanks never get polluted by unrelated text.
  if (rule.type === "email" || rule.key === "email_address" || rule.key.toLowerCase().includes("email")) {
    for (const line of lines) {
      const m = line.text.match(EMAIL_REGEX);
      if (m && !BANK_SUPPORT_EMAIL_RE.test(m[1])) {
        return {
          fieldId: rule.id,
          key: rule.key,
          label: rule.label,
          type: rule.type,
          value: m[1],
          source: "heuristic",
          matchedLine: line.text,
          page: line.page,
          column: line.column,
          confidence: 65,
        };
      }
    }
  }

  return null;
}

export function detectBestTemplate(
  doc: ParsedPdfDocument,
  templates: SheetTemplate[],
  fallbackId: string
): SheetTemplate {
  const haystack = normalizeForMatching(doc.fullText);
  let bestTemplate = templates.find((t) => t.id === fallbackId) || templates[0];
  let bestScore = -1;

  for (const tpl of templates) {
    let score = 0;

    if (tpl.id === "tpl-bilingual" && (doc.script === "bilingual" || doc.script === "urdu")) {
      score += 4;
    }

    for (const kw of tpl.detectKeywords) {
      const normKw = normalizeForMatching(kw);
      if (normKw && haystack.includes(normKw)) {
        score += 4;
      }
    }
    for (const field of tpl.fields) {
      for (const anchor of field.anchors) {
        const normAnchor = normalizeForMatching(anchor);
        if (normAnchor.length >= 4 && haystack.includes(normAnchor)) {
          score += 1;
          break;
        }
      }
    }
    if (score > bestScore) {
      bestScore = score;
      bestTemplate = tpl;
    }
  }

  return bestTemplate;
}

/**
 * Main Offline Mini AI extraction pipeline:
 * 1. Learned Memory (rules explicitly taught by user)
 * 2. Spatial Table / Form Pair Matcher (2-col & 4-col grid aware, section & occurrence aware)
 * 3. Custom Regex
 * 4. Inline / RTL / Next-line Anchor
 * 5. Safe Type Heuristic (only when form pair was not explicitly blank)
 */
export function extractFieldsFromDocument(
  doc: ParsedPdfDocument,
  template: SheetTemplate,
  learnedRules: LearnedRule[] = [],
  customSynonyms: CustomSynonymEntry[] = [],
  aiConfig: AiMiniToolsConfig = DEFAULT_AI_TOOLS_CONFIG
): ExtractionResult {
  const fields: ExtractedFieldValue[] = [];
  const rowValues: Record<string, string> = {};
  const candidateLines = (doc.segments?.length ?? 0) > 0 ? doc.segments : (doc.lines ?? []);
  const learnedByKey = new Map<string, LearnedRule>();
  for (const r of learnedRules) {
    if (r.templateId === template.id && !learnedByKey.has(r.fieldKey)) {
      learnedByKey.set(r.fieldKey, r);
    }
  }
  const matchingMode = aiConfig?.matchingMode || "balanced";
  const hasNonSigCardMatch = doc.pairs.some((p) => !isSignatureCardSection(p.section));

  const synsByKey = new Map<string, CustomSynonymEntry[]>();
  for (const syn of customSynonyms) {
    let list = synsByKey.get(syn.targetKey);
    if (!list) {
      list = [];
      synsByKey.set(syn.targetKey, list);
    }
    list.push(syn);
  }

  const allKnownAnchors = new Set<string>();
  const candidateAnchorsByKey = new Map<string, string[]>();
  for (const f of template.fields) {
    allKnownAnchors.add(normalizeForMatching(f.label));
    for (const a of f.anchors) {
      const norm = normalizeForMatching(a);
      if (norm) allKnownAnchors.add(norm);
    }
    const aliases = FIELD_ALIASES[f.key] ?? [];
    for (const alias of aliases) {
      const norm = normalizeForMatching(alias);
      if (norm) allKnownAnchors.add(norm);
    }
    const keySyns = synsByKey.get(f.key);
    if (keySyns) {
      for (const syn of keySyns) {
        const norm = normalizeForMatching(syn.phrase);
        if (norm) allKnownAnchors.add(norm);
      }
    }
    if (!candidateAnchorsByKey.has(f.key)) {
      candidateAnchorsByKey.set(
        f.key,
        [...new Set([f.label, ...f.anchors, ...aliases])].map((a) => a.trim()).filter(Boolean)
      );
    }
  }

  const claimedPairIds = new Set<string>();
  const resolvedByIndex = new Map<number, ExtractedFieldValue>();
  const smartCandidates: Array<{
    idx: number;
    rule: FieldRule;
    hit: ExtractedFieldValue & { matchedPairId?: string };
  }> = [];

  for (let idx = 0; idx < template.fields.length; idx++) {
    const rule = template.fields[idx];
    // Tier 1: User-taught learned memory rule
    const learnedRule = learnedByKey.get(rule.key);
    if (learnedRule) {
      const pairHit = matchLearnedRuleToPair(learnedRule, doc.pairs);
      if (pairHit) {
        const cleaned = pairHit.value ? cleanValueByType(pairHit.value, rule.type) : "";
        if (pairHit.id && !/\s\/\s/.test(pairHit.label)) {
          claimedPairIds.add(pairHit.id);
        }
        resolvedByIndex.set(idx, {
          fieldId: rule.id,
          key: rule.key,
          label: rule.label,
          type: rule.type,
          value: cleaned,
          source: cleaned ? "learned" : "missing",
          matchedLine: `${pairHit.label}: ${pairHit.value || "(blank)"}`,
          sourceLabel: pairHit.label,
          section: pairHit.section,
          occurrence: pairHit.occurrence,
          page: pairHit.page,
          normX: pairHit.normX,
          normY: pairHit.normY,
          normW: pairHit.normW,
          normH: pairHit.normH,
          confidence: cleaned ? 100 : 0,
          aiReason: cleaned
            ? `Learned memory · "${pairHit.label}" · p.${pairHit.page} · 100%`
            : `Learned label "${pairHit.label}" is blank on p.${pairHit.page}`,
          originalValue: cleaned,
          learnedRuleId: learnedRule.id,
        });
        rowValues[rule.key] = cleaned;
        continue;
      }
    }

    // Tier 2 candidate evaluation (resolved in descending confidence order below so exact matches claim boxes first)
    const smartHit = trySmartTableMatch(
      rule,
      doc.pairs,
      customSynonyms,
      matchingMode,
      claimedPairIds,
      candidateAnchorsByKey.get(rule.key),
      hasNonSigCardMatch
    );
    if (smartHit) {
      smartCandidates.push({ idx, rule, hit: smartHit });
    }
  }

  const CORE_CANONICAL_KEYS = new Set([
    "title_of_account",
    "name_as_per_cnic",
    "full_name",
    "account_number",
    "iban",
    "cif_no",
    "identity_no",
    "father_husband_name",
    "mother_name",
    "cnic_issue_date",
    "cnic_expiry_date",
    "date_of_birth",
    "opening_date",
    "place_of_birth",
    "country_of_birth",
    "country_of_residence",
    "nationality",
    "gender",
    "religion",
    "marital_status",
    "residence_status",
    "present_address",
    "present_address_1",
    "present_address_2",
    "present_city",
    "permanent_address",
    "permanent_city",
    "mobile_no",
    "alternate_mobile_no",
    "residence_phone",
    "office_phone",
    "account_type",
    "branch_name",
    "branch_code",
    "currency",
    "zakat_exempted",
    "fatca_status",
    "purpose_of_account",
    "employer_name",
    "occupation",
    "business_address",
    "source_of_income",
    "mandate_of_account",
    "email_address",
    "next_of_kin_name",
    "next_of_kin_cnic",
    "next_of_kin_relation",
    "next_of_kin_contact",
    "funds_provider_name",
    "funds_provider_cnic",
    "funds_provider_father_name",
    "funds_provider_address",
    "funds_provider_capacity",
    "funds_provider_relation",
    "funds_from",
    "remitter_name",
    "remitter_cnic",
    "remitter_address",
    "remitter_relationship",
    "remitter_country",
    "remitter_contact",
  ]);

  // Assign non-combined PDF pairs to highest-priority and highest-confidence field first
  smartCandidates.sort((a, b) => {
    const aCore = CORE_CANONICAL_KEYS.has(a.rule.key) ? 1000 : 0;
    const bCore = CORE_CANONICAL_KEYS.has(b.rule.key) ? 1000 : 0;
    return (bCore + (b.hit.confidence ?? 0)) - (aCore + (a.hit.confidence ?? 0));
  });

  const isAddressRuleKey = (k: string) => /address/i.test(k);

  for (const cand of smartCandidates) {
    let chosen: (ExtractedFieldValue & { matchedPairId?: string }) | null = cand.hit;
    if (chosen.matchedPairId && claimedPairIds.has(chosen.matchedPairId)) {
      chosen = trySmartTableMatch(
        cand.rule,
        doc.pairs,
        customSynonyms,
        matchingMode,
        claimedPairIds,
        candidateAnchorsByKey.get(cand.rule.key),
        hasNonSigCardMatch
      );
    }
    if (!chosen) continue;

    const { matchedPairId, ...cleanHit } = chosen;
    if (cleanHit.source === "smart-table" && cleanHit.value) {
      if (matchedPairId && !/\s\/\s/.test(cleanHit.sourceLabel || "") && !isAddressRuleKey(cand.rule.key)) {
        claimedPairIds.add(matchedPairId);
      }
      resolvedByIndex.set(cand.idx, {
        ...cleanHit,
        ocrConfidence: doc.ocrUsed ? doc.ocrConfidence : undefined,
        originalValue: cleanHit.value,
      });
      rowValues[cand.rule.key] = cleanHit.value;
    } else if (cleanHit.source === "missing" && cleanHit.sourceLabel) {
      if (matchedPairId && !/\s\/\s/.test(cleanHit.sourceLabel) && !isAddressRuleKey(cand.rule.key)) {
        claimedPairIds.add(matchedPairId);
      }
      resolvedByIndex.set(cand.idx, {
        ...cleanHit,
        value: "",
        originalValue: "",
      });
      rowValues[cand.rule.key] = "";
    }
  }

  for (let idx = 0; idx < template.fields.length; idx++) {
    const resolved = resolvedByIndex.get(idx);
    if (resolved) {
      fields.push(resolved);
      continue;
    }
    const rule = template.fields[idx];

    // Tier 3–5: Regex -> Anchor -> Safe Heuristic (strict blank preservation when absent)
    const rawMatch =
      tryRegexRule(rule, doc.fullText, candidateLines) ||
      tryAnchorMatch(rule, candidateLines, allKnownAnchors) ||
      (candidateLines !== doc.lines ? tryAnchorMatch(rule, doc.lines, allKnownAnchors) : null) ||
      tryHeuristicMatch(rule, candidateLines);

    // Final safety gate so anchor/heuristic fallbacks also obey Designation, Next of Kin, Employer, Address, and CNIC Date guards
    const guardLabel =
      rawMatch?.matchedLine?.split(/[:\-=]/)[0]?.trim() ||
      rawMatch?.sourceLabel ||
      rawMatch?.matchedLine ||
      rule.label;
    const match =
      rawMatch &&
      isPairAllowedForRule(rule.key, guardLabel, rawMatch.value, rawMatch.section || "", rule.label)
        ? rawMatch
        : null;

    if (match) {
      const reason =
        match.source === "regex"
          ? `Pattern regex match${match.page ? ` · p.${match.page}` : ""} · ${match.confidence ?? 90}%`
          : match.source === "heuristic"
          ? `Format heuristic${match.page ? ` · p.${match.page}` : ""} · ${match.confidence ?? 70}%`
          : `Label anchor "${match.sourceLabel || rule.label}"${match.page ? ` · p.${match.page}` : ""} · ${match.confidence ?? 80}%`;
      fields.push({
        ...match,
        aiReason: reason,
        ocrConfidence: doc.ocrUsed ? doc.ocrConfidence : undefined,
        originalValue: match.value,
      });
      rowValues[rule.key] = match.value;
    } else {
      fields.push({
        fieldId: rule.id,
        key: rule.key,
        label: rule.label,
        type: rule.type,
        value: "",
        source: "missing",
        confidence: 0,
        originalValue: "",
      });
      rowValues[rule.key] = "";
    }
  }

  // Tier 6 (Auto-run default): Semantic Mini AI pass across unresolved fields + preview fix suggestions
  let finalFields = fields;
  if (aiConfig?.autoMatchOnDrop !== false) {
    const aiResp = offlineSmartExtract(
      doc,
      template,
      finalFields,
      learnedRules,
      customSynonyms,
      aiConfig
    );
    if (aiResp.fields.length > 0) {
      const aiMap = new Map(aiResp.fields.map((item) => [item.key, item]));
      finalFields = finalFields.map((f) => {
        if (f.value.trim() || f.sourceLabel) return f;
        const hit = aiMap.get(f.key);
        if (!hit || !hit.value.trim()) return f;
        if (!isPairAllowedForRule(f.key, hit.sourceLabel || f.label, hit.value, hit.section || "", f.label)) return f;
        rowValues[f.key] = hit.value;
        return {
          ...f,
          value: hit.value,
          source: "mini-ai",
          sourceLabel: hit.sourceLabel || f.sourceLabel,
          section: hit.section || f.section,
          page: hit.page ?? f.page,
          normX: hit.normX ?? f.normX,
          normY: hit.normY ?? f.normY,
          normW: hit.normW ?? f.normW,
          normH: hit.normH ?? f.normH,
          confidence: hit.confidence,
          aiReason: hit.aiReason || `Semantic AI · ${hit.confidence}%`,
          originalValue: hit.value,
        };
      });
    }

    finalFields = enrichPreviewSuggestions(
      doc,
      finalFields,
      template,
      customSynonyms,
      aiConfig
    );
  }

  // Post-extraction Branch Code / Branch Name separation pass:
  // If a combined "0452 - Layyah Main Branch" landed in `branch`, `branch_code`, or `branch_name`,
  // split it cleanly into separate `branch_code` ("0452") and `branch_name` ("Layyah Main Branch").
  const codeField = finalFields.find((f) => f.key === "branch_code");
  const nameField = finalFields.find((f) => f.key === "branch_name");
  const combinedField = finalFields.find((f) => f.key === "branch");
  const rawCodeVal = (rowValues.branch_code ?? "").trim();
  const rawNameVal = (rowValues.branch_name ?? "").trim();
  const rawBranchVal = (rowValues.branch ?? "").trim();

  let cleanCode = rawCodeVal;
  let cleanName = rawNameVal;
  let fallbackBranchMeta: { sourceLabel: string; page?: number; normX?: number; normY?: number; normW?: number; normH?: number; section?: string; raw: string } | null = null;

  if (rawCodeVal) {
    const sp = splitBranchCodeAndName(rawCodeVal);
    if (sp.code) cleanCode = sp.code;
    if (!cleanName && sp.name) cleanName = sp.name;
  }
  if (rawNameVal) {
    const sp = splitBranchCodeAndName(rawNameVal);
    if (sp.name) cleanName = sp.name;
    if (!cleanCode && sp.code) cleanCode = sp.code;
  }
  if (rawBranchVal && (!cleanCode || !cleanName)) {
    const sp = splitBranchCodeAndName(rawBranchVal);
    if (!cleanCode && sp.code) cleanCode = sp.code;
    if (!cleanName && sp.name) cleanName = sp.name;
  }

  // Fallback: scan doc.pairs & doc.lines directly for "Branch | 1894 - CHOWK AZAM-LAYYAH ROAD"
  // even when the Excel template has only branch_code / branch_name (no combined `branch` field).
  const stripTrailingUrdu = (s: string) =>
    s.replace(/\s*(?:\/|\-)?\s*[\u0600-\u06FF][\u0600-\u06FF\s()\-]{0,36}$/, "").trim();

  if ((!cleanCode || !cleanName) && doc.pairs && doc.pairs.length > 0) {
    for (const p of doc.pairs) {
      const lblRaw = (p.label || "").trim();
      const lbl = stripTrailingUrdu(lblRaw) || lblRaw;
      const val = (p.value || "").trim();
      if (!val || !lbl) continue;
      if (/\b(address|adress|addr|officer|manager|date|iban|swift|phone|contact|email|form)\b/i.test(lbl)) continue;
      if (!/^(?:opening\s+)?(?:branch|br\.?)(?:\s*(?:code\s*(?:&|and|\/)\s*name|name\s*(?:&|and|\/)\s*code|details?|name|code|cd))?$/i.test(lbl)) {
        continue;
      }
      const sp = splitBranchCodeAndName(val);
      if (sp.code && sp.name) {
        if (!cleanCode) cleanCode = sp.code;
        if (!cleanName) cleanName = sp.name;
        fallbackBranchMeta = {
          sourceLabel: lbl,
          page: p.page,
          normX: p.normX,
          normY: p.normY,
          normW: p.normW,
          normH: p.normH,
          section: p.section,
          raw: val,
        };
        break;
      }
      if (!cleanCode && sp.code && /\b(code|cd)\b/i.test(lbl)) {
        cleanCode = sp.code;
        fallbackBranchMeta = fallbackBranchMeta ?? { sourceLabel: lbl, page: p.page, normX: p.normX, normY: p.normY, normW: p.normW, normH: p.normH, section: p.section, raw: val };
      }
      if (!cleanName && sp.name && /\bname\b/i.test(lbl)) {
        cleanName = sp.name;
        fallbackBranchMeta = fallbackBranchMeta ?? { sourceLabel: lbl, page: p.page, normX: p.normX, normY: p.normY, normW: p.normW, normH: p.normH, section: p.section, raw: val };
      }
    }
  }
  if ((!cleanCode || !cleanName) && doc.lines && doc.lines.length > 0) {
    for (const ln of doc.lines) {
      const txt = (ln.text || "").trim();
      const m = txt.match(/(?:^|\s)(?:opening\s+)?(?:branch|br\.?)(?:\s*(?:\/|\-)?\s*برانچ)?\s*[:\-]?\s*(\d{3,5}[A-Za-z]?\s*[-:/|,]\s*[A-Za-z][A-Za-z0-9\s\-/.,()]{2,60}?)(?:\s+Date\b|\s+تاریخ\b|\s+\d{2}[-/]\d{2}[-/]\d{4}|$)/i);
      if (!m) continue;
      const sp = splitBranchCodeAndName(m[1].trim());
      if (sp.code && sp.name) {
        if (!cleanCode) cleanCode = sp.code;
        if (!cleanName) cleanName = sp.name;
        const dim = doc.pageDimensions?.[ln.page] || { width: 612, height: 792 };
        fallbackBranchMeta = {
          sourceLabel: "Branch",
          page: ln.page,
          normX: Math.round(((ln.x || 36) / (dim.width || 612)) * 1000) / 1000,
          normY: Math.round((1 - (ln.y || 700) / (dim.height || 792)) * 1000) / 1000,
          normW: 0.32,
          normH: 0.026,
          raw: m[1].trim(),
        };
        break;
      }
    }
  }

  const cleanBranchSourceLabel = (lbl?: string): string => {
    const t = stripTrailingUrdu((lbl || "").trim()) || (lbl || "").trim();
    if (!t || /\b(account\s+opening\s+form|customer\s+information\s+form)\b/i.test(t)) return "Branch";
    return t;
  };

  if (cleanCode && cleanCode !== rawCodeVal) {
    rowValues.branch_code = cleanCode;
    if (codeField) {
      finalFields = finalFields.map((f) =>
        f.key === "branch_code"
          ? {
              ...f,
              value: cleanCode,
              source: f.value ? f.source : (combinedField?.source || nameField?.source || (fallbackBranchMeta ? "smart-table" : "heuristic")),
              sourceLabel: cleanBranchSourceLabel(f.sourceLabel || combinedField?.sourceLabel || nameField?.sourceLabel || fallbackBranchMeta?.sourceLabel),
              section: f.section || fallbackBranchMeta?.section,
              page: f.page ?? combinedField?.page ?? nameField?.page ?? fallbackBranchMeta?.page,
              normX: f.normX ?? combinedField?.normX ?? nameField?.normX ?? fallbackBranchMeta?.normX,
              normY: f.normY ?? combinedField?.normY ?? nameField?.normY ?? fallbackBranchMeta?.normY,
              normW: f.normW ?? combinedField?.normW ?? nameField?.normW ?? fallbackBranchMeta?.normW,
              normH: f.normH ?? combinedField?.normH ?? nameField?.normH ?? fallbackBranchMeta?.normH,
              confidence: f.confidence || combinedField?.confidence || nameField?.confidence || 92,
              aiReason: `Separated Branch Code from "${rawCodeVal || rawBranchVal || rawNameVal || fallbackBranchMeta?.raw}"`,
              originalValue: cleanCode,
            }
          : f
      );
    }
  }
  if (cleanName && cleanName !== rawNameVal) {
    rowValues.branch_name = cleanName;
    if (nameField) {
      finalFields = finalFields.map((f) =>
        f.key === "branch_name"
          ? {
              ...f,
              value: cleanName,
              source: f.value ? f.source : (combinedField?.source || codeField?.source || (fallbackBranchMeta ? "smart-table" : "heuristic")),
              sourceLabel: cleanBranchSourceLabel(f.sourceLabel || combinedField?.sourceLabel || codeField?.sourceLabel || fallbackBranchMeta?.sourceLabel),
              section: f.section || fallbackBranchMeta?.section,
              page: f.page ?? combinedField?.page ?? codeField?.page ?? fallbackBranchMeta?.page,
              normX: f.normX ?? combinedField?.normX ?? codeField?.normX ?? fallbackBranchMeta?.normX,
              normY: f.normY ?? combinedField?.normY ?? codeField?.normY ?? fallbackBranchMeta?.normY,
              normW: f.normW ?? combinedField?.normW ?? codeField?.normW ?? fallbackBranchMeta?.normW,
              normH: f.normH ?? combinedField?.normH ?? codeField?.normH ?? fallbackBranchMeta?.normH,
              confidence: f.confidence || combinedField?.confidence || codeField?.confidence || 92,
              aiReason: `Separated Branch Name from "${rawNameVal || rawBranchVal || rawCodeVal || fallbackBranchMeta?.raw}"`,
              originalValue: cleanName,
            }
          : f
      );
    }
  }
  // Keep combined `branch` formatted cleanly if both parts are present and `branch` is blank
  if (!rawBranchVal && (cleanCode || cleanName) && combinedField) {
    const derivedBranch = cleanCode && cleanName ? `${cleanCode} - ${cleanName}` : cleanName || cleanCode;
    rowValues.branch = derivedBranch;
    finalFields = finalFields.map((f) =>
      f.key === "branch"
        ? {
            ...f,
            value: derivedBranch,
            source: codeField?.source || nameField?.source || "heuristic",
            confidence: Math.max(codeField?.confidence || 0, nameField?.confidence || 0) || 85,
            aiReason: `Combined from Branch Code & Branch Name`,
            originalValue: derivedBranch,
          }
        : f
    );
  }

  // Sync any dynamic Excel Branch Code / Branch Name fields if present
  if (cleanCode || cleanName) {
    finalFields = finalFields.map((f) => {
      if (f.key === "branch_code" || f.key === "branch_name" || f.key === "branch") return f;
      const lblLow = `${f.key} ${f.label}`.toLowerCase();
      if (
        cleanCode &&
        !f.value.trim() &&
        /\b(branch|br\.?)\s*(code|cd)\b/i.test(lblLow) &&
        !/\bname\b/i.test(lblLow)
      ) {
        rowValues[f.key] = cleanCode;
        return {
          ...f,
          value: cleanCode,
          source: codeField?.source || combinedField?.source || "heuristic",
          confidence: codeField?.confidence || 88,
          aiReason: "Separated Branch Code",
          originalValue: cleanCode,
        };
      }
      if (
        cleanName &&
        !f.value.trim() &&
        /\b(branch|br\.?)\s*name\b/i.test(lblLow) &&
        !/\b(code|cd|address|adress)\b/i.test(lblLow)
      ) {
        rowValues[f.key] = cleanName;
        return {
          ...f,
          value: cleanName,
          source: nameField?.source || combinedField?.source || "heuristic",
          confidence: nameField?.confidence || 88,
          aiReason: "Separated Branch Name",
          originalValue: cleanName,
        };
      }
      return f;
    });
  }

  // Post-extraction Current Address 2-line split (Line 1 = locality/street, Line 2 = Tehsil/Dist):
  // Prefers Present/Current Address (falls back to Permanent Address only when Present is absent).
  const presentAddrField = finalFields.find((f) => f.key === "present_address");
  const permAddrField = finalFields.find((f) => f.key === "permanent_address");
  const line1Field = finalFields.find((f) => f.key === "present_address_1" || isPresentAddressLine1Label(f.label));
  const line2Field = finalFields.find((f) => f.key === "present_address_2" || isPresentAddressLine2Label(f.label));

  let preferredSingleAddr = cleanAddressText(
    presentAddrField?.value ||
      rowValues.present_address ||
      line1Field?.value ||
      rowValues.present_address_1 ||
      permAddrField?.value ||
      rowValues.permanent_address ||
      ""
  );

  let bestAddrField = presentAddrField?.value?.trim()
    ? presentAddrField
    : line1Field?.value?.trim()
    ? line1Field
    : permAddrField?.value?.trim()
    ? permAddrField
    : undefined;

  // If still empty, scan doc.pairs directly for an unmapped or existing address pair
  if (!preferredSingleAddr && doc.pairs && doc.pairs.length > 0) {
    const rawPair = doc.pairs.find(
      (p) =>
        /(present|residential|current|mailing)\s*address|^address$/i.test(p.label.trim()) &&
        p.value &&
        p.value.trim().length >= 6 &&
        !/^(undertaking|declaration|branch|bank)/i.test(p.section || "")
    );
    if (rawPair) {
      preferredSingleAddr = cleanAddressText(rawPair.value);
    }
  }

  if (preferredSingleAddr) {
    const hasExplicitLine1Field = finalFields.some(
      (f) => f.key === "present_address_1" || isPresentAddressLine1Label(f.label)
    );
    const hasExplicitLine2Field = finalFields.some(
      (f) => f.key === "present_address_2" || isPresentAddressLine2Label(f.label)
    );
    const [addrLine1, addrLine2] = splitAddressIntoTwoLines(
      preferredSingleAddr,
      52,
      true
    );

    if (addrLine1) {
      rowValues.present_address_1 = addrLine1;
    }
    if (addrLine2) {
      rowValues.present_address_2 = addrLine2;
    }
    if (!rowValues.present_address) {
      rowValues.present_address = preferredSingleAddr;
    }

    finalFields = finalFields.map((f) => {
      if (f.source === "manual" || f.source === "learned") return f;
      const tag = `${f.key} ${f.label}`.toLowerCase();
      const isForeign = /\b(business|bus\.?|company|firm|shop|office|employer|work|workplace|permanent|perm\.?|branch|bank)\b/.test(
        tag
      );
      if (isForeign) return f;

      const isLine1 =
        f.key === "present_address_1" ||
        isPresentAddressLine1Label(f.label) ||
        (!hasExplicitLine1Field && hasExplicitLine2Field && f.key === "present_address");

      const isLine2 =
        f.key === "present_address_2" ||
        isPresentAddressLine2Label(f.label);

      if (isLine1 && addrLine1) {
        rowValues[f.key] = addrLine1;
        return {
          ...f,
          value: addrLine1,
          source: bestAddrField?.source || f.source || "smart-table",
          sourceLabel: bestAddrField?.sourceLabel || f.sourceLabel || "Present Address",
          section: bestAddrField?.section || f.section,
          page: bestAddrField?.page ?? f.page,
          normX: bestAddrField?.normX ?? f.normX,
          normY: bestAddrField?.normY ?? f.normY,
          normW: bestAddrField?.normW ?? f.normW,
          normH: bestAddrField?.normH ?? f.normH,
          confidence: Math.max(f.confidence || 0, bestAddrField?.confidence || 92),
          aiReason: addrLine2
            ? `Split "${bestAddrField?.sourceLabel || "Present Address"}" -> Line 1 (before Tehsil/District)`
            : `Matched "${bestAddrField?.sourceLabel || "Present Address"}" -> Line 1`,
          originalValue: addrLine1,
        };
      }
      if (isLine2) {
        if (addrLine2) {
          rowValues[f.key] = addrLine2;
          return {
            ...f,
            value: addrLine2,
            source: bestAddrField?.source || "smart-table",
            sourceLabel: bestAddrField?.sourceLabel || f.sourceLabel || "Present Address",
            section: bestAddrField?.section || f.section,
            page: bestAddrField?.page ?? f.page,
            normX: bestAddrField?.normX ?? f.normX,
            normY: bestAddrField?.normY ?? f.normY,
            normW: bestAddrField?.normW ?? f.normW,
            normH: bestAddrField?.normH ?? f.normH,
            confidence: bestAddrField?.confidence || 92,
            aiReason: `Split "${bestAddrField?.sourceLabel || "Present Address"}" -> Line 2 (Tehsil/District)`,
            originalValue: addrLine2,
          };
        }
        rowValues[f.key] = "";
        return {
          ...f,
          value: "",
          source: "missing",
          sourceLabel: bestAddrField?.sourceLabel,
          confidence: 0,
          originalValue: "",
        };
      }
      return f;
    });
  } else {
    finalFields = finalFields.map((f) => {
      if (f.source === "manual" || f.source === "learned") return f;
      if (
        f.key === "present_address_1" ||
        f.key === "present_address_2" ||
        isPresentAddressLine1Label(f.label) ||
        isPresentAddressLine2Label(f.label)
      ) {
        rowValues[f.key] = "";
        return {
          ...f,
          value: "",
          source: "missing",
          sourceLabel: presentAddrField?.sourceLabel,
          confidence: 0,
          originalValue: "",
        };
      }
      return f;
    });
  }

  // Post-extraction Title of Account vs Opening Date cross-verification pass:
  // Prevents PDF header layout collision where "Account Title" and "Opening Date" swap values or dates land in Title
  const titleField = finalFields.find((f) => f.key === "title_of_account");
  const openDateField = finalFields.find((f) => f.key === "opening_date");
  const custNameField = finalFields.find((f) => f.key === "name_as_per_cnic" || f.key === "full_name");

  let curTitle = (rowValues.title_of_account ?? "").trim();
  let curOpenDate = (rowValues.opening_date ?? "").trim();
  const curCustName = (rowValues.name_as_per_cnic ?? rowValues.full_name ?? "").trim();

  const titleIsDate = Boolean(curTitle && parseFlexibleDate(curTitle) !== null);
  const dateIsDate = Boolean(curOpenDate && parseFlexibleDate(curOpenDate) !== null);
  const dateIsName = Boolean(
    curOpenDate &&
      !dateIsDate &&
      /[A-Za-z\u0600-\u06FF]/.test(curOpenDate) &&
      !/\d{3,}/.test(curOpenDate)
  );

  // Case 1: Swapped — title has a valid date, while opening_date has text/name
  if (titleIsDate && dateIsName) {
    const tmp = curTitle;
    curTitle = curOpenDate;
    curOpenDate = tmp;
  } else if (titleIsDate && !curOpenDate) {
    // Case 2: Date landed in title_of_account, opening_date was empty
    curOpenDate = curTitle;
    curTitle = "";
  } else if (dateIsName && !curTitle) {
    // Case 3: Customer name landed in opening_date, title_of_account was empty
    curTitle = curOpenDate;
    curOpenDate = "";
  }

  // If title_of_account is still empty, but customer name is present, default title_of_account to individual name
  if (!curTitle && curCustName && !parseFlexibleDate(curCustName)) {
    curTitle = curCustName;
  }

  if (curTitle !== (rowValues.title_of_account ?? "").trim()) {
    rowValues.title_of_account = curTitle;
    if (titleField) {
      finalFields = finalFields.map((f) =>
        f.key === "title_of_account"
          ? {
              ...f,
              value: curTitle,
              source: f.value ? f.source : (custNameField?.source || "heuristic"),
              sourceLabel: f.sourceLabel || custNameField?.sourceLabel,
              confidence: f.confidence || custNameField?.confidence || 88,
              aiReason: "Verified Account Title (separated from Opening Date)",
              originalValue: curTitle,
            }
          : f
      );
    }
  }

  if (curOpenDate !== (rowValues.opening_date ?? "").trim()) {
    rowValues.opening_date = curOpenDate;
    if (openDateField) {
      finalFields = finalFields.map((f) =>
        f.key === "opening_date"
          ? {
              ...f,
              value: curOpenDate,
              confidence: f.confidence || 88,
              aiReason: "Verified Opening Date (separated from Account Title)",
              originalValue: curOpenDate,
            }
          : f
      );
    }
  }

  // Strip stray leading 3-5 digit code prefix from account_type (e.g. "4559 — Asaan" -> "Asaan")
  const rawAcctType = (rowValues.account_type ?? "").trim();
  if (rawAcctType) {
    const cleanedAcctType = rawAcctType.replace(/^\d{3,5}\s*[—–\-/:|]+\s*(?=[A-Za-z])/, "").trim();
    if (cleanedAcctType && cleanedAcctType !== rawAcctType) {
      rowValues.account_type = cleanedAcctType;
      finalFields = finalFields.map((f) =>
        f.key === "account_type"
          ? {
              ...f,
              value: cleanedAcctType,
              originalValue: f.originalValue === rawAcctType ? cleanedAcctType : f.originalValue,
              aiReason: "Removed leading code prefix from Account Type",
            }
          : f
      );
    }
  }

  // Guard title_of_account against mandate words (e.g. "individual", "single", "joint")
  const curTitleFinal = (rowValues.title_of_account ?? "").trim();
  if (
    curTitleFinal &&
    /^(individual|single|joint|either\s+or\s+survivor|any\s+one|jointly|sole)$/i.test(curTitleFinal)
  ) {
    if (!rowValues.mandate_of_account) {
      rowValues.mandate_of_account = curTitleFinal;
    }
    const replacementTitle = curCustName && !parseFlexibleDate(curCustName) ? curCustName : "";
    rowValues.title_of_account = replacementTitle;
    finalFields = finalFields.map((f) =>
      f.key === "title_of_account"
        ? {
            ...f,
            value: replacementTitle,
            aiReason: "Prevented Mandate value from overwriting Title of Account",
          }
        : f
    );
  }

  // Guard address fields against bare occupation words (e.g. "LABOUR", "SALARIED", "SERVICES")
  // or boilerplate declaration phrases (e.g. "I/We hereby undertake that...")
  const addrKeys = [
    "present_address",
    "permanent_address",
    "business_address",
    "employer_address",
    "funds_provider_address",
    "remitter_address",
  ];
  for (const ak of addrKeys) {
    const val = (rowValues[ak] ?? "").trim();
    if (!val) continue;
    if (BARE_OCCUPATION_RE.test(val) || UNDERTAKING_BOILERPLATE_RE.test(val)) {
      rowValues[ak] = "";
      finalFields = finalFields.map((f) =>
        f.key === ak
          ? {
              ...f,
              value: "",
              originalValue: "",
              source: "missing",
              sourceLabel: undefined,
              section: undefined,
              matchedLine: undefined,
              page: undefined,
              confidence: 0,
              aiReason: BARE_OCCUPATION_RE.test(val)
                ? `Rejected occupation word "${val}" from address field`
                : "Rejected declaration/undertaking text from address field",
            }
          : f
      );
    }
  }

  return {
    templateId: template.id,
    templateName: template.name,
    fileName: doc.fileName,
    extractedAt: doc.extractedAt,
    fields: finalFields,
    rowValues,
    rawText: doc.fullText,
    pageCount: doc.pageCount,
    hasTextLayer: doc.hasTextLayer,
    ocrUsed: doc.ocrUsed,
    ocrConfidence: doc.ocrConfidence,
    script: doc.script,
    hasSideBySideColumns: doc.hasSideBySideColumns,
    hasLegacyEncodedUrdu: doc.hasLegacyEncodedUrdu,
  };
}

/**
 * Finds an existing row in the Master Sheet representing the same record
 * (matching on primary keys like Account Number, IBAN, CNIC, CIF No, Invoice #).
 */
export function findMatchingMasterRow(
  extractedValues: Record<string, string>,
  template: SheetTemplate,
  allRows: MasterRow[]
): { row: MasterRow; matchedBy: string } | null {
  const candidateRows = allRows.filter((r) => r.templateId === template.id);
  if (candidateRows.length === 0) return null;

  const keysToCheck =
    template.primaryKeys && template.primaryKeys.length > 0
      ? template.primaryKeys
      : template.fields.filter((f) => f.required).slice(0, 2).map((f) => f.key);

  for (const key of keysToCheck) {
    const incoming = (extractedValues[key] ?? "").trim().toLowerCase();
    if (!incoming || incoming.length < 3) continue;

    const match = candidateRows.find(
      (r) => (r.values[key] ?? "").trim().toLowerCase() === incoming
    );
    if (match) {
      const fieldLabel = template.fields.find((f) => f.key === key)?.label || key;
      return { row: match, matchedBy: fieldLabel };
    }
  }

  return null;
}

/**
 * Builds field-by-field comparison between incoming PDF values and an existing Master Sheet row.
 */
export function computeRowDiff(
  extractedValues: Record<string, string>,
  existingRow: MasterRow,
  template: SheetTemplate
): RowFieldDiff[] {
  return template.fields.map((field) => {
    const existingValue = (existingRow.values[field.key] ?? "").trim();
    const incomingValue = (extractedValues[field.key] ?? "").trim();
    const cmp = compareExcelAndPdfValues(field.key, field.label, existingValue, incomingValue);

    if (cmp.status === "match" || (!existingValue && !incomingValue)) {
      return { key: field.key, label: field.label, existingValue, incomingValue, status: "same" };
    }
    if (cmp.status === "new") {
      return { key: field.key, label: field.label, existingValue, incomingValue, status: "new" };
    }
    if (cmp.status === "pdf_blank") {
      return { key: field.key, label: field.label, existingValue, incomingValue, status: "blank-incoming" };
    }
    return { key: field.key, label: field.label, existingValue, incomingValue, status: "changed" };
  });
}
