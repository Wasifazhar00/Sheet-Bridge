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
    const label = stripCorruptedGlyphs(normalizeUrduText(rawLabel))
      .replace(/[:?]+$/, "")
      .trim();
    const value = stripCorruptedGlyphs(normalizeUrduText(rawValue)).trim();
    if (!label || label.length > 120) return;
    if (isUnderscoreLine(label) || IGNORE_EXACT.has(label)) return;
    // Skip legal numbered paragraphs on declaration pages
    if (/^\d+\.\s*I\/?\s*We\b/i.test(label) || value.length > 600) return;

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
      if (/^(?:\d+\.|[a-c]\.)\s*I\/?\s*We\b/i.test(rowText) || currentSection === "BRANCH USE") {
        // Still allow detecting section transitions below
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

        // Determine if this row is a continuation of the previous row (wrapped label/value)
        const isTightWrap = yGap <= 14.5;
        const leftHasLabel = leftHalf.some((t) => t.x < cols.leftValStart);
        const leftHasValue = leftHalf.some((t) => t.x >= cols.leftValStart);
        const rightHasLabel = rightHalf.some((t) => t.x < cols.rightValStart);
        const rightHasValue = rightHalf.some((t) => t.x >= cols.rightValStart);

        // Continuation-only line for wrapped label or value (e.g. "Amount", "Transactions", "PERSON -", "50,000/month)")
        if (
          isTightWrap &&
          !leftHasLabel &&
          leftHasValue &&
          lastLeftPairIdx !== null &&
          !rightHasLabel &&
          !rightHasValue
        ) {
          const contText = joinCluster(leftHalf);
          // Skip parenthetical echoes of the label itself (e.g. "(IBAN)" under the IBAN subtitle)
          const parentLabel = pairs[lastLeftPairIdx].label;
          if (contText && !/^[A-Z]\.\s+/.test(contText) && contText.replace(/[()]/g, "").trim().toLowerCase() !== parentLabel.toLowerCase()) {
            pairs[lastLeftPairIdx].value = `${pairs[lastLeftPairIdx].value} ${contText}`.trim();
          }
          lastRowY = row.y;
          continue;
        }

        if (
          isTightWrap &&
          !rightHasLabel &&
          rightHasValue &&
          lastRightPairIdx !== null &&
          !leftHasLabel &&
          !leftHasValue
        ) {
          const contText = joinCluster(rightHalf);
          if (contText) {
            pairs[lastRightPairIdx].value = `${pairs[lastRightPairIdx].value} ${contText}`.trim();
          }
          lastRowY = row.y;
          continue;
        }

        // Wrapped label continuation words directly below a label (e.g. "Amount", "Transactions", "Required")
        if (
          isTightWrap &&
          ((leftHasLabel && !leftHasValue && rightHasLabel && !rightHasValue) ||
            (leftHasLabel && !leftHasValue && rightHalf.length === 0) ||
            (rightHasLabel && !rightHasValue && leftHalf.length === 0))
        ) {
          const leftTxt = joinCluster(leftHalf);
          const rightTxt = joinCluster(rightHalf);
          const isLabelWrapWord = (txt: string) =>
            /^(Amount|Transactions|Required|Name|Status|Type|No\.?|Number|Address)$/i.test(txt.trim());

          if (leftTxt && isLabelWrapWord(leftTxt) && lastLeftPairIdx !== null) {
            pairs[lastLeftPairIdx].label = `${pairs[lastLeftPairIdx].label} ${leftTxt}`.trim();
            if (rightTxt && isLabelWrapWord(rightTxt) && lastRightPairIdx !== null) {
              pairs[lastRightPairIdx].label = `${pairs[lastRightPairIdx].label} ${rightTxt}`.trim();
            }
            lastRowY = row.y;
            continue;
          }
          if (rightTxt && isLabelWrapWord(rightTxt) && lastRightPairIdx !== null && !leftTxt) {
            pairs[lastRightPairIdx].label = `${pairs[lastRightPairIdx].label} ${rightTxt}`.trim();
            lastRowY = row.y;
            continue;
          }
        }

        // Detect PDF.js merged token spanning from left value into right label (e.g. "Defence Forces Employee Monthly Income" with a right value at x>=rightValStart)
        let workingLeft = leftHalf;
        let workingRight = rightHalf;
        if (!rightHasLabel && rightHasValue && leftHalf.length > 0) {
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
        const wRightHasLabel = workingRight.some((t) => t.x < cols.rightValStart);

        // Standard left pair (Label1 | Value1)
        let newLeftIdx: number | null = null;
        if (leftHasLabel) {
          const lTokens = workingLeft.filter((t) => t.x < cols.leftValStart);
          const vTokens = workingLeft.filter((t) => t.x >= cols.leftValStart);
          const lText = joinCluster(lTokens);

          if (/^Next\s+of\s+Kin\s+Name$/i.test(lText)) {
            currentSection = "NEXT OF KIN";
          } else if (/^PEP\s+Exposed$/i.test(lText)) {
            currentSection = "PEP";
          } else if (/^Employer\s+Name$/i.test(lText)) {
            currentSection = "EMPLOYER";
          }

          let vText = joinCluster(vTokens);
          const vX = vTokens[0]?.x ?? cols.leftValStart;
          const rightFirstX = workingRight[0]?.x ?? 9999;
          const rightStartsCloseToLeftVal =
            vTokens.length > 0 &&
            (rightFirstX < cols.rightValStart ||
              rightFirstX - (vTokens[vTokens.length - 1].x + vTokens[vTokens.length - 1].width) < 75);
          if (!wRightHasLabel && rightHasValue && !/^(Present|Permanent|Employer|FATCA|Country\s+of\s+Tax|Account|Title|Mode|Estimated|IBAN|Source|Purpose|Beneficial|Debit|Cheque|Name|Father|Mother)/i.test(lText)) {
            // Leave split normally
          } else if (!wRightHasLabel && workingRight.length > 0 && rightStartsCloseToLeftVal) {
            const combinedRight = joinCluster(workingRight);
            vText = vText ? `${vText} ${combinedRight}` : combinedRight;
          }

          const before = pairs.length;
          pushPair(page, currentSection, lText, vText, lTokens[0].x, vX, row.y, pageWidth, pageHeight);
          if (pairs.length > before) {
            newLeftIdx = pairs.length - 1;
          }
        }

        // Standard right pair (Label2 | Value2)
        let newRightIdx: number | null = null;
        if (wRightHasLabel) {
          const rLabelTokens = workingRight.filter((t) => t.x < cols.rightValStart);
          const rValTokens = workingRight.filter((t) => t.x >= cols.rightValStart);
          const rLabel = joinCluster(rLabelTokens);
          const rVal = joinCluster(rValTokens);
          const before = pairs.length;
          pushPair(
            page,
            currentSection,
            rLabel,
            rVal,
            rLabelTokens[0].x,
            rValTokens[0]?.x ?? cols.rightValStart,
            row.y,
            pageWidth,
            pageHeight
          );
          if (pairs.length > before) {
            newRightIdx = pairs.length - 1;
          }
        }

        // Handle mixed wrap where left starts a new pair AND right only has wrapped value from previous row
        if (!rightHasLabel && rightHasValue && newLeftIdx === null && lastRightPairIdx !== null && isTightWrap) {
          pairs[lastRightPairIdx].value = `${pairs[lastRightPairIdx].value} ${joinCluster(rightHalf)}`.trim();
        }

        lastLeftPairIdx = newLeftIdx;
        lastRightPairIdx = newRightIdx;
      } else {
        // 2-column / Urdu-English table fallback: split at the largest visual gap (handles multi-word labels & RTL Urdu!)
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

            // Detect Urdu RTL "Value | Label" layout (right side is Urdu label/keyword or ends with ':', left side is value/digits)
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

            pushPair(
              page,
              currentSection,
              leftText,
              rightText,
              labelX,
              valX,
              row.y,
              pageWidth,
              pageHeight
            );
          }
        }
        lastLeftPairIdx = null;
        lastRightPairIdx = null;
      }

      lastRowY = row.y;
    }
  }

  return { pairs, hasLegacyEncodedUrdu };
}
