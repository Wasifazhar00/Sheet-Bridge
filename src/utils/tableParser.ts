import type { FormKeyValuePair, PdfTextToken } from "../types";
import { isCorruptedGlyphNoise, normalizeForMatching, normalizeUrduText, stripCorruptedGlyphs } from "./urduText";

interface RawRow {
  y: number;
  tokens: PdfTextToken[];
}

const SECTION_PATTERNS: { re: RegExp; name: string }[] = [
  { re: /CUSTOMER\s+INFORMATION/i, name: "CUSTOMER INFORMATION" },
  { re: /ACCOUNT\s+INFORMATION/i, name: "ACCOUNT INFORMATION" },
  { re: /ACCOUNTHOLDER\s+DECLARATION/i, name: "ACCOUNTHOLDER DECLARATION" },
  { re: /FATCA\s+Information\s+Section/i, name: "FATCA" },
  { re: /Common\s+Reporting\s+Section/i, name: "CRS" },
  { re: /SPECIMEN\s+SIGNATURE\s+CARD/i, name: "SIGNATURE CARD" },
  { re: /FOR\s+BRANCH\s+USE/i, name: "BRANCH USE" },
];

const IGNORE_EXACT = new Set([
  ")",
  "(",
  "-",
  "__",
]);

function isUnderscoreLine(text: string): boolean {
  return /^_{4,}$/.test(text.trim());
}

/**
 * Checks whether a token starts with a known inline "Label: Value" pattern
 * such as "Issue Date: 09-12-2026" or "Branch: 1001 - SAMPLE MAIN ROAD".
 */
const URDU_KNOWN_LABEL_RE =
  /(نام|ولدیت|والد|زوجہ|شوہر|ماں|والدہ|پتہ|موجودہ|مستقل|شہر|شناختی|فون|موبائل|رابطہ|تاریخ|پیدائش|جنس|مذہب|قومیت|پیشہ|آمدن|ذریعہ|عہدہ|محکمہ|اکاؤنٹ|برانچ|شاخ|دستخط|کیفیت|نوعیت|نمبر|رقم|ای\s*میل|کاروبار)/;

function parseInlineColon(text: string): { label: string; value: string } | null {
  const m = text.match(/^([A-Za-z\u0600-\u06FF][A-Za-z0-9\u0600-\u06FF\s/&().\-]{1,46}):\s*(.+)$/);
  if (!m) return null;
  const label = m[1].trim();
  const value = m[2].trim();
  if (!label || !value) return null;
  // Avoid false splits on URLs or timestamps
  if (/^https?$/i.test(label) || /^\d{1,2}$/.test(label)) return null;
  // Bilingual form headers like "Name : نام" or "Signature : دستخط" have an English label + short Urdu label translation
  const labelIsLatinOnly = /^[A-Za-z0-9\s/&().\-]+$/.test(label);
  const valueIsUrduLabel =
    /^[\u0600-\u06FF\s:：()/\-]+$/.test(value) && value.length <= 36 && URDU_KNOWN_LABEL_RE.test(value);
  if (labelIsLatinOnly && valueIsUrduLabel) return null;
  return { label, value };
}

function groupTokensIntoRows(tokens: PdfTextToken[]): RawRow[] {
  const sorted = [...tokens].sort((a, b) => {
    const dy = b.y - a.y;
    if (Math.abs(dy) > 4.0) return dy;
    return a.x - b.x;
  });

  const rows: RawRow[] = [];
  for (const t of sorted) {
    const last = rows[rows.length - 1];
    if (!last || Math.abs(t.y - last.y) > 4.2) {
      rows.push({ y: t.y, tokens: [t] });
    } else {
      last.tokens.push(t);
    }
  }
  for (const r of rows) {
    if (r.tokens.length > 1) {
      r.tokens.sort((a, b) => a.x - b.x);
    }
  }
  return rows;
}

function joinCluster(tokens: PdfTextToken[]): string {
  return tokens
    .map((t) => t.text.trim())
    .filter(Boolean)
    .join(" ")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Detects whether a row sits inside a 4-column form grid (Label1 | Val1 | Label2 | Val2)
 * using the page width and token X anchors.
 */
function detectPageColumnBoundaries(rows: RawRow[], pageWidth: number): {
  midX: number;
  leftValStart: number;
  rightValStart: number;
  hasFourColumns: boolean;
} {
  // Count tokens appearing near typical 4-column right-label zone (~45%–56% of width)
  const rightLabelHits = rows.filter((r) =>
    r.tokens.some((t) => t.x >= pageWidth * 0.45 && t.x <= pageWidth * 0.56)
  ).length;
  const rightValHits = rows.filter((r) =>
    r.tokens.some((t) => t.x >= pageWidth * 0.70)
  ).length;

  const hasFourColumns = rightLabelHits >= 3 && rightValHits >= 2;

  return {
    midX: pageWidth * 0.48,
    leftValStart: pageWidth * 0.18,
    rightValStart: pageWidth * 0.70,
    hasFourColumns,
  };
}

const BANKING_LABEL_TOKENS_RE =
  /\b(title|account|acct|acc|a\/?c|number|no\.?|num|holder|name|father|husband|mother|maiden|pob|cob|dob|birth|date|dated|opening|issue|issued|expiry|expired|valid|validity|doe|doi|cnic|nic|snic|identity|id|address|adress|present|permanent|current|residential|residence|resident|city|state|tehsil|district|zila|country|email|e-mail|mail|mobile|mob|cell|phone|contact|tel|res|off|office|work|fax|profession|occupation|income|salary|turnover|expected|annual|monthly|employer|business|company|dept|department|employee|cmc|grade|bs|bps|posting|product|choosen|chosen|mandate|currency|zakat|exempted|purpose|source|fund|funds|provider|capacity|relation|relationship|rishta|branch|br\.?|code|cd|cif|debit|card|cheque|book|fatca|crs|kin|nominee|nok|waris|remitter|remittance|sender|gender|sex|marital|religion|nationality|status|mode|type|details|information|instruction|customer|applicant)\b/i;

function partitionTokensIntoLabelAndValue(
  tokens: PdfTextToken[],
  isRightSide: boolean,
  pageWidth: number
): {
  labelTokens: PdfTextToken[];
  valTokens: PdfTextToken[];
  hasExplicitLabel: boolean;
  hasExplicitValue: boolean;
} {
  if (tokens.length === 0) {
    return { labelTokens: [], valTokens: [], hasExplicitLabel: false, hasExplicitValue: false };
  }

  // 1. Check for token with inline colon ':' e.g. "Branch: 1001" or "CNIC: 35201-..."
  const colonIdx = tokens.findIndex((t) => t.text.includes(":") && !/https?:/i.test(t.text));
  if (colonIdx >= 0) {
    const colTok = tokens[colonIdx];
    const cPos = colTok.text.indexOf(":");
    const preColon = colTok.text.slice(0, cPos).trim();
    const postColon = colTok.text.slice(cPos + 1).trim();

    const labelTokens = [...tokens.slice(0, colonIdx)];
    if (preColon) labelTokens.push({ ...colTok, text: preColon });
    const valTokens: PdfTextToken[] = [];
    if (postColon) valTokens.push({ ...colTok, x: colTok.x + 25, text: postColon });
    valTokens.push(...tokens.slice(colonIdx + 1));

    if (labelTokens.length > 0) {
      return {
        labelTokens,
        valTokens,
        hasExplicitLabel: true,
        hasExplicitValue: valTokens.length > 0,
      };
    }
  }

  if (tokens.length === 1) {
    const single = tokens[0];
    const text = single.text.trim();
    const isLabel =
      (BANKING_LABEL_TOKENS_RE.test(text) || URDU_KNOWN_LABEL_RE.test(text)) &&
      text.length <= 42 &&
      !/^\d{5,}/.test(text);
    if (isLabel) {
      return { labelTokens: [single], valTokens: [], hasExplicitLabel: true, hasExplicitValue: false };
    }
    return { labelTokens: [], valTokens: [single], hasExplicitLabel: false, hasExplicitValue: true };
  }

  // 2. Multi-token adaptive split: find the natural visual gap between label and value
  let bestSplit = -1;
  let maxScore = -1;

  for (let i = 0; i < tokens.length - 1; i++) {
    const curTok = tokens[i];
    const nextTok = tokens[i + 1];
    const curEnd = curTok.x + (curTok.width || Math.max(14, curTok.text.length * 5.6));
    const gap = nextTok.x - curEnd;

    const leftText = tokens.slice(0, i + 1).map((t) => t.text).join(" ").trim();
    const rightText = tokens.slice(i + 1).map((t) => t.text).join(" ").trim();
    const leftHasLabelWord = BANKING_LABEL_TOKENS_RE.test(leftText) || URDU_KNOWN_LABEL_RE.test(leftText);

    let splitScore = gap;
    if (leftHasLabelWord) splitScore += 25;
    if (/^(\d|mr\b|mrs\b|ms\b|syed|muhammad|house|flat|plot|shop|chak|tehsil|distt)/i.test(rightText)) {
      splitScore += 20;
    }

    if (gap >= 7 && splitScore > maxScore) {
      maxScore = splitScore;
      bestSplit = i;
    }
  }

  if (bestSplit >= 0 && maxScore >= 12) {
    return {
      labelTokens: tokens.slice(0, bestSplit + 1),
      valTokens: tokens.slice(bestSplit + 1),
      hasExplicitLabel: true,
      hasExplicitValue: true,
    };
  }

  const allText = tokens.map((t) => t.text).join(" ").trim();
  const allLooksLikeLabel =
    (BANKING_LABEL_TOKENS_RE.test(allText) || URDU_KNOWN_LABEL_RE.test(allText)) &&
    allText.length <= 54 &&
    !/\b\d{5,}\b/.test(allText) &&
    !/^(mr|mrs|ms|syed|dr)\b/i.test(allText);

  if (allLooksLikeLabel) {
    return { labelTokens: tokens, valTokens: [], hasExplicitLabel: true, hasExplicitValue: false };
  }

  const fallbackBoundary = isRightSide ? pageWidth * 0.70 : pageWidth * 0.22;
  const lToks = tokens.filter((t) => t.x < fallbackBoundary);
  const vToks = tokens.filter((t) => t.x >= fallbackBoundary);
  return {
    labelTokens: lToks.length > 0 ? lToks : tokens.slice(0, 1),
    valTokens: lToks.length > 0 ? vToks : tokens.slice(1),
    hasExplicitLabel: lToks.length > 0,
    hasExplicitValue: vToks.length > 0,
  };
}

/**
 * Offline Mini AI Spatial Form & Table Parser.
 * Converts positioned PDF tokens into clean, section-aware, occurrence-indexed
 * FormKeyValuePairs across 2-column and 4-column grids, keeping empty cells empty
 * and merging wrapped multi-line labels & values accurately.
 */
export function extractStructuredFormPairs(
  pageTokensList: { page: number; width: number; height: number; tokens: PdfTextToken[] }[]
): { pairs: FormKeyValuePair[]; hasLegacyEncodedUrdu: boolean } {
  const pairs: FormKeyValuePair[] = [];
  const labelOccurrences = new Map<string, number>();
  let currentSection = "HEADER";
  let hasLegacyEncodedUrdu = false;

  const pushPair = (
    page: number,
    section: string,
    rawLabel: string,
    rawValue: string,
    labelX: number,
    valueX: number,
    y: number,
    pageWidth: number,
    pageHeight: number
  ) => {
    let label = stripCorruptedGlyphs(normalizeUrduText(rawLabel))
      .replace(/[:?]+$/, "")
      .trim();
    const value = stripCorruptedGlyphs(normalizeUrduText(rawValue)).trim();
    if (!label || label.length > 120) return;
    if (isUnderscoreLine(label) || IGNORE_EXACT.has(label)) return;
    // Skip legal numbered paragraphs on declaration pages
    if (/^\d+\.\s*I\/?\s*We\b/i.test(label) || value.length > 600) return;
    // Handle top-of-page form title banners (e.g. "ASAAN ACCOUNT OPENING FORM (")
    if (/\b(?:asaan\s+|assan\s+|asan\s+)?(?:account\s+opening\s+form|customer\s+information\s+form|account\s+opening\s+application)\b/i.test(label)) {
      if (/^\d{3,5}\s*[-:/]\s*[A-Za-z]{3,}/.test(value)) {
        label = "Branch";
      } else {
        return;
      }
    }

    const norm = normalizeForMatching(label);
    const nextOcc = (labelOccurrences.get(norm) ?? 0) + 1;
    labelOccurrences.set(norm, nextOcc);

    const safeW = pageWidth || 612;
    const safeH = pageHeight || 792;
    const estValW = Math.max(48, Math.min(safeW * 0.42, (value.length || label.length) * 5.8 + 16));
    const normXRaw = (value ? valueX : labelX) / safeW;
    const normW = Math.round(Math.min(0.92 - normXRaw, estValW / safeW) * 1000) / 1000;

    pairs.push({
      id: `kv-p${page}-${pairs.length}`,
      page,
      section,
      label,
      value,
      occurrence: nextOcc,
      labelX: Math.round(labelX),
      valueX: Math.round(valueX),
      y: Math.round(y),
      normX: Math.round(normXRaw * 1000) / 1000,
      normY: Math.round((1 - y / safeH) * 1000) / 1000,
      normW: Math.max(0.06, normW),
      normH: 0.026,
    });
  };

  for (const pageData of pageTokensList) {
    const { page, width: pageWidth, height: pageHeight, tokens } = pageData;

    // 1. Filter out legacy corrupted Urdu subtitle tokens while tracking presence
    const cleanTokens: PdfTextToken[] = [];
    for (const tok of tokens) {
      if (isCorruptedGlyphNoise(tok.text)) {
        hasLegacyEncodedUrdu = true;
        continue;
      }
      if (isUnderscoreLine(tok.text) || IGNORE_EXACT.has(tok.text.trim())) continue;
      const stripped = stripCorruptedGlyphs(tok.text);
      if (!stripped || /^[\p{M}\p{C}\s_\-–—|]+$/u.test(stripped)) continue;
      cleanTokens.push({ ...tok, text: stripped });
    }

    const rows = groupTokensIntoRows(cleanTokens);
    const cols = detectPageColumnBoundaries(rows, pageWidth);

    // Track last left/right pair so wrapped continuation lines attach cleanly
    let lastLeftPairIdx: number | null = null;
    let lastRightPairIdx: number | null = null;
    let lastRowY = 9999;

    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const row = rows[rIdx];
      const rowText = joinCluster(row.tokens);
      const yGap = Math.abs(lastRowY - row.y);

      // Skip page footer timestamps/headers we handle separately
      if (/^Print\s+date\s*&\s*time:/i.test(rowText)) {
        const inline = parseInlineColon(rowText);
        if (inline) {
          pushPair(page, currentSection, inline.label, inline.value, row.tokens[0].x, row.tokens[0].x + 90, row.y, pageWidth, pageHeight);
        }
        lastLeftPairIdx = null;
        lastRightPairIdx = null;
        lastRowY = row.y;
        continue;
      }

      // Check for signature officer pattern: name directly above "Account Opening Officer" (may share row with "Branch Manager")
      if (row.tokens.some((t) => /^Account\s+Opening\s+Officer$/i.test(t.text.trim())) && rIdx > 0) {
        const officerTok = row.tokens.find((t) => /^Account\s+Opening\s+Officer$/i.test(t.text.trim()))!;
        const prevRow = rows[rIdx - 1];
        const prevLeft = prevRow.tokens.filter((t) => Math.abs(t.x - officerTok.x) < 120);
        const prevText = joinCluster(prevLeft);
        if (
          prevText &&
          Math.abs(prevRow.y - row.y) <= 28 &&
          /^[A-Za-z\s.]{3,45}$/.test(prevText)
        ) {
          pushPair(page, "SIGNATURE CARD", "Account Opening Officer", prevText, officerTok.x, prevLeft[0].x, row.y, pageWidth, pageHeight);
        }
        lastLeftPairIdx = null;
        lastRightPairIdx = null;
        lastRowY = row.y;
        continue;
      }

      // Skip long legal terms & conditions paragraphs
      if (/^(?:\d+\.|[a-c]\.)\s*I\/?\s*We\b/i.test(rowText)) {
        const matchedSec = SECTION_PATTERNS.find((sp) => sp.re.test(rowText));
        if (matchedSec) {
          currentSection = matchedSec.name;
          lastLeftPairIdx = null;
          lastRightPairIdx = null;
        }
        lastRowY = row.y;
        continue;
      }

      // Detect section headers
      const matchedSection = SECTION_PATTERNS.find((sp) => sp.re.test(rowText));
      if (matchedSection && row.tokens.length <= 4) {
        currentSection = matchedSection.name;
        lastLeftPairIdx = null;
        lastRightPairIdx = null;
        lastRowY = row.y;
        continue;
      }

      // Check for standalone inline colon pairs (e.g. "Account Opening Date: 09-12-2026" or "Branch: ... | Date: ...")
      const colonTokens = row.tokens.filter((t) => parseInlineColon(t.text));
      if (colonTokens.length > 0 && colonTokens.length === row.tokens.length) {
        for (const ct of colonTokens) {
          const parsed = parseInlineColon(ct.text);
          if (parsed) {
            pushPair(page, currentSection, parsed.label, parsed.value, ct.x, ct.x + 80, row.y, pageWidth, pageHeight);
          }
        }
        lastLeftPairIdx = null;
        lastRightPairIdx = null;
        lastRowY = row.y;
        continue;
      }

      // Skip right-side photo instructions on Signature Card
      const filteredTokens = row.tokens.filter(
        (t) => !/Paste passport size picture|case of Personal Withdrawal/i.test(t.text)
      );
      if (filteredTokens.length === 0) {
        lastRowY = row.y;
        continue;
      }

      // 2. Partition row tokens into Left Half and Right Half
      if (cols.hasFourColumns) {
        const leftHalf = filteredTokens.filter((t) => t.x < cols.midX);
        const rightHalf = filteredTokens.filter((t) => t.x >= cols.midX);

        // Detect PDF.js merged token spanning from left value into right label
        let workingLeft = leftHalf;
        let workingRight = rightHalf;
        if (leftHalf.length > 0 && rightHalf.length > 0) {
          const lastLeftTok = leftHalf[leftHalf.length - 1];
          const mergedMatch = lastLeftTok.text.match(
            /^(.+?)\s+(Monthly Income|Annual Income|Date of Birth|Nationality|Gender|CIF No|Marital Status|Contact No|Identity No|CNIC Expiry Date|Employer Sub-Group|Consumer Segment|Department|Referral Type|Zakat Exemption Type|PEP Category)$/i
          );
          if (mergedMatch) {
            workingLeft = [
              ...leftHalf.slice(0, -1),
              { ...lastLeftTok, text: mergedMatch[1].trim() },
            ];
            workingRight = [
              { ...lastLeftTok, x: cols.midX + 12, text: mergedMatch[2].trim() },
              ...rightHalf,
            ];
          }
        }

        const isTightWrap = yGap <= 14.5;
        const leftParts = partitionTokensIntoLabelAndValue(workingLeft, false, pageWidth);
        const rightParts = partitionTokensIntoLabelAndValue(workingRight, true, pageWidth);

        // Continuation lines for wrapped label or value
        if (
          isTightWrap &&
          !leftParts.hasExplicitLabel &&
          leftParts.hasExplicitValue &&
          lastLeftPairIdx !== null &&
          !rightParts.hasExplicitLabel &&
          !rightParts.hasExplicitValue
        ) {
          const contText = joinCluster(leftParts.valTokens);
          const parentLabel = pairs[lastLeftPairIdx].label;
          if (
            contText &&
            !/^[A-Z]\.\s+/.test(contText) &&
            contText.replace(/[()]/g, "").trim().toLowerCase() !== parentLabel.toLowerCase()
          ) {
            pairs[lastLeftPairIdx].value = `${pairs[lastLeftPairIdx].value} ${contText}`.trim();
          }
          lastRowY = row.y;
          continue;
        }

        if (
          isTightWrap &&
          !rightParts.hasExplicitLabel &&
          rightParts.hasExplicitValue &&
          lastRightPairIdx !== null &&
          !leftParts.hasExplicitLabel &&
          !leftParts.hasExplicitValue
        ) {
          const contText = joinCluster(rightParts.valTokens);
          if (contText) {
            pairs[lastRightPairIdx].value = `${pairs[lastRightPairIdx].value} ${contText}`.trim();
          }
          lastRowY = row.y;
          continue;
        }

        // Standard left pair (Label1 | Value1)
        let newLeftIdx: number | null = null;
        if (leftParts.hasExplicitLabel) {
          const lText = joinCluster(leftParts.labelTokens);
          let vText = joinCluster(leftParts.valTokens);

          if (/^Next\s+of\s+Kin\s+Name$/i.test(lText)) {
            currentSection = "NEXT OF KIN";
          } else if (/^PEP\s+Exposed$/i.test(lText)) {
            currentSection = "PEP";
          } else if (/^Employer\s+Name$/i.test(lText)) {
            currentSection = "EMPLOYER";
          }

          const lX = leftParts.labelTokens[0]?.x ?? 36;
          const vX = leftParts.valTokens[0]?.x ?? (cols.midX * 0.45);

          const before = pairs.length;
          pushPair(page, currentSection, lText, vText, lX, vX, row.y, pageWidth, pageHeight);
          if (pairs.length > before) {
            newLeftIdx = pairs.length - 1;
          }
        }

        // Standard right pair (Label2 | Value2)
        let newRightIdx: number | null = null;
        if (rightParts.hasExplicitLabel) {
          const rLabel = joinCluster(rightParts.labelTokens);
          const rVal = joinCluster(rightParts.valTokens);
          const rX = rightParts.labelTokens[0]?.x ?? cols.midX;
          const rvX = rightParts.valTokens[0]?.x ?? cols.rightValStart;

          const before = pairs.length;
          pushPair(page, currentSection, rLabel, rVal, rX, rvX, row.y, pageWidth, pageHeight);
          if (pairs.length > before) {
            newRightIdx = pairs.length - 1;
          }
        }

        // Handle mixed wrap where left is new pair AND right only has wrapped value
        if (
          !rightParts.hasExplicitLabel &&
          rightParts.hasExplicitValue &&
          lastRightPairIdx !== null &&
          isTightWrap
        ) {
          pairs[lastRightPairIdx].value = `${pairs[lastRightPairIdx].value} ${joinCluster(rightParts.valTokens)}`.trim();
        }

        lastLeftPairIdx = newLeftIdx ?? (leftParts.hasExplicitValue ? lastLeftPairIdx : null);
        lastRightPairIdx = newRightIdx ?? (rightParts.hasExplicitValue ? lastRightPairIdx : null);
      } else {
        // 2-column / Urdu-English table fallback: split at largest visual gap
        const isTightWrap = yGap <= 14.5;
        if (filteredTokens.length >= 2) {
          let maxGap = -1;
          let splitIdx = 0;
          for (let i = 0; i < filteredTokens.length - 1; i++) {
            const curEnd = filteredTokens[i].x + (filteredTokens[i].width || 0);
            const g = filteredTokens[i + 1].x - curEnd;
            if (g > maxGap) {
              maxGap = g;
              splitIdx = i;
            }
          }
          if (maxGap >= 10) {
            const leftCluster = filteredTokens.slice(0, splitIdx + 1);
            const rightCluster = filteredTokens.slice(splitIdx + 1);
            let leftText = joinCluster(leftCluster);
            let rightText = joinCluster(rightCluster);
            let labelX = leftCluster[0].x;
            let valX = rightCluster[0].x;

            const rightHasUrdu = /[\u0600-\u06FF]/.test(rightText);
            const leftHasUrdu = /[\u0600-\u06FF]/.test(leftText);
            const leftEndsColon = /[:：]$/.test(leftText);
            const rightEndsColon = /[:：]$/.test(rightText);
            const rightIsRtlLabel =
              rightHasUrdu &&
              rightText.length <= 42 &&
              !leftEndsColon &&
              (!leftHasUrdu ||
                /^\d[\d\-\/\s]+$/.test(leftText) ||
                rightEndsColon ||
                URDU_KNOWN_LABEL_RE.test(rightText) ||
                (rightCluster[0].x >= pageWidth * 0.45 && rightText.length <= leftText.length + 4));
            if (rightIsRtlLabel) {
              const tmp = leftText;
              leftText = rightText;
              rightText = tmp;
              labelX = rightCluster[0].x;
              valX = leftCluster[0].x;
            }

            const before = pairs.length;
            pushPair(page, currentSection, leftText, rightText, labelX, valX, row.y, pageWidth, pageHeight);
            if (pairs.length > before) {
              lastLeftPairIdx = pairs.length - 1;
            }
          }
        } else if (filteredTokens.length === 1 && isTightWrap && lastLeftPairIdx !== null) {
          const tok = filteredTokens[0];
          if (tok.x >= pageWidth * 0.28) {
            pairs[lastLeftPairIdx].value = `${pairs[lastLeftPairIdx].value} ${tok.text.trim()}`.trim();
          }
        }
      }

      lastRowY = row.y;
    }
  }

  return { pairs, hasLegacyEncodedUrdu };
}
