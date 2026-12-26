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

const DATE_REGEX =
  /\b(\d{4}[-\/.]\d{1,2}[-\/.]\d{1,2}|\d{1,2}[-\/.]\d{1,2}[-\/.]\d{2,4}|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+\d{4})\b/i;

const CURRENCY_REGEX =
  /(?:USD|EUR|GBP|CAD|AUD|INR|PKR|Rs\.?|روپے|AED|SAR|SGD|JPY|CHF|[$€£¥₹])?\s*(-?\d{1,3}(?:,\d{3})*(?:\.\d{1,2})|-?\d+(?:\.\d{1,2}))/;

const EMAIL_REGEX = /\b([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})\b/;
const PHONE_REGEX = /(\+?\d[\d\s().\-]{7,}\d)/;
const CNIC_REGEX = /\b\d{5}-\d{7}-\d\b/;
const IBAN_REGEX = /\b[A-Z]{2}\d{2}[A-Z0-9]{10,30}\b/;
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
  if (rule.key.includes("iban") && IBAN_REGEX.test(v)) return 18;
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

const FORBIDDEN_DESIGNATION_LABELS =
  /(operating\s+instructions?|mode\s+of\s+operation|mandate|account\s+type|marital\s+status|ss\s+card|specimen\s+signature)/i;

const STRICT_EXPLICIT_LABEL_KEYS: Record<string, RegExp> = {
  next_of_kin_name: /(next\s*of\s*kin|\bnok\b|nominee|waris|kin\s*name|emergency\s*contact|وارث)/i,
  next_of_kin_cnic: /(next\s*of\s*kin|\bnok\b|nominee|waris|وارث)/i,
  next_of_kin_relation: /(next\s*of\s*kin|\bnok\b|nominee|waris|وارث)/i,
  next_of_kin_contact: /(next\s*of\s*kin|\bnok\b|nominee|waris|وارث)/i,
  employer_name: /(employer|company\s*name|organization|organisation|office\s*name|آجر|ادارہ)/i,
  cnic_issue_date: /(issue|issued|issuance|تاریخ\s*اجراء|اجراء)/i,
  cnic_expiry_date: /(expir|valid\s*till|valid\s*upto|تاریخ\s*تنسیخ|میعاد)/i,
};

function isSignatureCardSection(section: string): boolean {
  return /SIGNATURE\s+CARD/i.test(section || "");
}

function isPairAllowedForRule(ruleKey: string, pairLabel: string, pairValue: string, pairSection: string): boolean {
  const fk = ruleKey.toLowerCase();
  const isSigCard = isSignatureCardSection(pairSection);

  // Never allow Designation to come from Specimen Signature Card or Operating Instructions / "Single"
  if (fk === "designation") {
    if (isSigCard) return false;
    if (FORBIDDEN_DESIGNATION_LABELS.test(pairLabel)) return false;
    if (pairValue && FORBIDDEN_DESIGNATION_VALUES.test(pairValue.trim())) return false;
  }

  // Strict explicit-label requirement for Next of Kin, Employer Name, Business Name, CNIC Issue/Expiry Date
  const reqRe = STRICT_EXPLICIT_LABEL_KEYS[fk];
  if (reqRe && !reqRe.test(pairLabel)) {
    return false;
  }
  if (
    /(employer|business|company|firm|enterprise|shop).*name|name.*(employer|business|company|firm|enterprise|shop)/i.test(fk) &&
    !/(employer|business|company|firm|enterprise|organization|organisation|shop|office|work|proprietor|کاروبار|ادارہ)/i.test(pairLabel)
  ) {
    return false;
  }
  if (
    /(account_title|title_of_account)/i.test(fk) &&
    /^(name|customer\s*name|applicant\s*name|full\s*name)$/i.test(pairLabel.replace(/[:\s]+$/g, "").trim())
  ) {
    return false;
  }

  // Never pull Next of Kin / Employer / Address / Dates / Family names from Signature Card summary page
  if (
    isSigCard &&
    !SS_CARD_EXCLUSIVE_KEYS.has(fk) &&
    /(next_of_kin|employer|father|mother|city|address|issue|expiry|birth|dob|occupation|salary|income|religion|marital|nationality)/.test(fk)
  ) {
    return false;
  }

  // Never let bare "Date" / "Dated" / "Print Date" match CNIC Issue or Expiry Date
  if (
    /^(date|dated|print\s*date|form\s*date|تاریخ)$/i.test(pairLabel.replace(/[:\s]+$/g, "").trim()) &&
    /(issue|expiry|birth|dob)/.test(fk)
  ) {
    return false;
  }

  return true;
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
    if (!isPairAllowedForRule(rule.key, pair.label, pair.value, pair.section)) continue;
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
        if (cleaned && !looksLikeAnotherFormLabel(cleaned, allKnownAnchors)) {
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
          if (cleaned) {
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
  // Strictly limit blind pattern heuristics to globally unambiguous shapes (Email & IBAN)
  // so missing/blank dates, phones, or CNICs never get polluted by unrelated neighboring numbers.
  if (rule.type === "email" || rule.key === "email_address" || rule.key.toLowerCase().includes("email")) {
    for (const line of lines) {
      const m = line.text.match(EMAIL_REGEX);
      if (m) {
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

  if (rule.key === "iban" || rule.key.toLowerCase().includes("iban")) {
    for (const line of lines) {
      const m = line.text.replace(/\s+/g, "").match(/PK\d{2}[A-Z]{4}\d{16}/i);
      if (m) {
        return {
          fieldId: rule.id,
          key: rule.key,
          label: rule.label,
          type: rule.type,
          value: m[0].toUpperCase(),
          source: "heuristic",
          matchedLine: line.text,
          page: line.page,
          column: line.column,
          confidence: 75,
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
  const candidateLines = doc.segments.length > 0 ? doc.segments : doc.lines;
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

  // Assign non-combined PDF pairs to highest-confidence field first
  smartCandidates.sort((a, b) => (b.hit.confidence ?? 0) - (a.hit.confidence ?? 0));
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
      if (matchedPairId && !/\s\/\s/.test(cleanHit.sourceLabel || "")) {
        claimedPairIds.add(matchedPairId);
      }
      resolvedByIndex.set(cand.idx, {
        ...cleanHit,
        ocrConfidence: doc.ocrUsed ? doc.ocrConfidence : undefined,
        originalValue: cleanHit.value,
      });
      rowValues[cand.rule.key] = cleanHit.value;
    } else if (cleanHit.source === "missing" && cleanHit.sourceLabel) {
      if (matchedPairId && !/\s\/\s/.test(cleanHit.sourceLabel)) {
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

    // Final safety gate so anchor/heuristic fallbacks also obey Designation, Next of Kin, Employer, and CNIC Date guards
    const match =
      rawMatch &&
      isPairAllowedForRule(rule.key, rawMatch.sourceLabel || rawMatch.matchedLine || rule.label, rawMatch.value, rawMatch.section || "")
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
        rowValues[f.key] = hit.value;
        return {
          ...f,
          value: hit.value,
          source: "mini-ai",
          sourceLabel: hit.sourceLabel || f.sourceLabel,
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

    if (existingValue === incomingValue) {
      return { key: field.key, label: field.label, existingValue, incomingValue, status: "same" };
    }
    if (!existingValue && incomingValue) {
      return { key: field.key, label: field.label, existingValue, incomingValue, status: "new" };
    }
    if (existingValue && !incomingValue) {
      return { key: field.key, label: field.label, existingValue, incomingValue, status: "blank-incoming" };
    }
    return { key: field.key, label: field.label, existingValue, incomingValue, status: "changed" };
  });
}
