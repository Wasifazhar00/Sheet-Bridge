import JSZip from "jszip";
import type {
  AnalyzedSheetInfo,
  BrainBlockedMapping,
  CustomSynonymEntry,
  ProgressCallback,
  SheetTemplate,
  WorkbookProfile,
} from "../types";
import { columnIndexToLetter } from "./excelEngine";
import type { AccountPacketType } from "./accountPacketRules";
import { classifyBankingValue, isMappingBlockedByMemory } from "./contextExpert";
import { explainFieldToLabel } from "./semanticBrain";
import { normalizeForMatching } from "./urduText";
import {
  cleanAddressText,
  formatDateDMY,
  hasCombinedBranchCodeAndName,
  isAccountTitleLabel,
  isOpeningDateLabel,
  isPresentAddressLine1Label,
  isPresentAddressLine2Label,
  isPureBranchCode,
  parseFlexibleDate,
  splitAddressIntoTwoLines,
  splitBranchCodeAndName,
} from "./validation";
import {
  applyAntiSwapPenalty,
  classifyFieldSection,
  isSeparatorOnlyText,
  parseWorksheetMergesFromXml,
} from "./workbookAnalyzer";

function escapeXml(value: string): string {
  return value
    // Strip invalid XML 1.0 control chars (common in PDF text streams) so Excel never rejects the .xlsx zip
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, "")
    .replace(/\r\n?/g, "\n")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function colLettersToIndex(letters: string): number {
  let idx = 0;
  for (let i = 0; i < letters.length; i++) {
    idx = idx * 26 + (letters.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function parseCellRef(ref: string): { col: number; row: number } {
  const m = ref.match(/^([A-Z]+)(\d+)$/i);
  if (!m) return { col: 0, row: 1 };
  return { col: colLettersToIndex(m[1].toUpperCase()), row: parseInt(m[2], 10) };
}

/**
 * Checks whether a value is safe to write as a numeric Excel cell (<v>)
 * while keeping banking IDs, phone numbers, CNICs, IBANs, and leading-zero codes as text!
 */
function shouldWriteAsNumber(value: string): boolean {
  if (!value) return false;
  if (/^0\d+/.test(value)) return false; // Preserve leading zeros (e.g. 03294766024, 0045201)
  if (!/^-?\d+(?:\.\d+)?$/.test(value)) return false;
  const digitsOnly = value.replace(/[^0-9]/g, "");
  if (digitsOnly.length > 12) return false; // Never lose precision on account/ID numbers
  const num = Number(value);
  return Number.isFinite(num);
}

function buildCellXml(cellRef: string, value: string, styleAttr: string | null): string {
  const sPart = styleAttr ? ` s="${styleAttr}"` : "";
  if (value === "") {
    return `<c r="${cellRef}"${sPart}/>`;
  }
  if (shouldWriteAsNumber(value)) {
    return `<c r="${cellRef}"${sPart}><v>${value}</v></c>`;
  }
  const preserveSpace = /^\s|\s$|\n/.test(value) ? ' xml:space="preserve"' : "";
  return `<c r="${cellRef}"${sPart} t="inlineStr"><is><t${preserveSpace}>${escapeXml(value)}</t></is></c>`;
}

interface BatchCellWrite {
  cellRef: string;
  col: number;
  row: number;
  value: string;
  preferredStyle: string | null;
}

interface InspectedCell {
  value: string;
  style: string | null;
  isFormula: boolean;
}

function inspectRowsInSheetXml(
  sheetXml: string,
  targetRows: Set<number>,
  sharedStrings: string[]
): Map<string, InspectedCell> {
  const result = new Map<string, InspectedCell>();
  if (targetRows.size === 0) return result;
  const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/gi;
  let rm: RegExpExecArray | null;
  while ((rm = rowRe.exec(sheetXml)) !== null) {
    const rMatch = rm[1].match(/\br="(\d+)"/i);
    if (!rMatch) continue;
    const rowNum = parseInt(rMatch[1], 10);
    if (!targetRows.has(rowNum) || !rm[2]) continue;

    const cellScanRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/gi;
    let cm: RegExpExecArray | null;
    while ((cm = cellScanRe.exec(rm[2])) !== null) {
      const refMatch = cm[1].match(/\br="([A-Z]+\d+)"/i);
      if (!refMatch) continue;
      const cellRef = refMatch[1].toUpperCase();
      const sMatch = cm[1].match(/\bs="([^"]*)"/i);
      const isFormula = Boolean(cm[2] && /<f\b/i.test(cm[2]));
      result.set(cellRef, {
        value: getPlainCellValue(cm[0], sharedStrings),
        style: sMatch ? sMatch[1] : null,
        isFormula,
      });
    }
  }
  return result;
}

function updateRowInnerWithWrites(
  inner: string,
  rowWrites: BatchCellWrite[],
  skipIfFormula: boolean,
  writtenRefs: Set<string>,
  formulaSkippedRefs: Set<string>
): string {
  const sortedWrites = [...rowWrites].sort((a, b) => a.col - b.col);
  interface ExistingCellSeg {
    col: number;
    ref: string;
    start: number;
    end: number;
    style: string | null;
    isFormula: boolean;
    raw: string;
  }
  const existing: ExistingCellSeg[] = [];
  const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/gi;
  let cm: RegExpExecArray | null;
  while ((cm = cellRe.exec(inner)) !== null) {
    const refMatch = cm[1].match(/\br="([A-Z]+)(\d+)"/i);
    if (!refMatch) continue;
    const ref = `${refMatch[1].toUpperCase()}${refMatch[2]}`;
    const sMatch = cm[1].match(/\bs="([^"]*)"/i);
    existing.push({
      col: colLettersToIndex(refMatch[1].toUpperCase()),
      ref,
      start: cm.index,
      end: cm.index + cm[0].length,
      style: sMatch ? sMatch[1] : null,
      isFormula: Boolean(cm[2] && /<f\b/i.test(cm[2])),
      raw: cm[0],
    });
  }

  const parts: string[] = [];
  let cursor = 0;
  let wIdx = 0;

  for (const ex of existing) {
    if (ex.start > cursor) {
      parts.push(inner.slice(cursor, ex.start));
    }
    while (wIdx < sortedWrites.length && sortedWrites[wIdx].col < ex.col) {
      const w = sortedWrites[wIdx++];
      parts.push(buildCellXml(w.cellRef, w.value, w.preferredStyle));
      writtenRefs.add(w.cellRef);
    }
    if (wIdx < sortedWrites.length && sortedWrites[wIdx].col === ex.col) {
      const w = sortedWrites[wIdx++];
      if (skipIfFormula && ex.isFormula) {
        parts.push(ex.raw);
        formulaSkippedRefs.add(w.cellRef);
      } else {
        parts.push(buildCellXml(w.cellRef, w.value, ex.style ?? w.preferredStyle));
        writtenRefs.add(w.cellRef);
      }
    } else {
      parts.push(ex.raw);
    }
    cursor = ex.end;
  }

  if (cursor < inner.length) {
    parts.push(inner.slice(cursor));
  }
  while (wIdx < sortedWrites.length) {
    const w = sortedWrites[wIdx++];
    parts.push(buildCellXml(w.cellRef, w.value, w.preferredStyle));
    writtenRefs.add(w.cellRef);
  }
  return parts.join("");
}

/**
 * Applies an arbitrary batch of cell writes into <sheetData> in ONE single XML pass,
 * keeping ascending row & column order and preserving every untouched attribute, style, and formula.
 */
function applyBatchCellsToSheetXml(
  sheetXml: string,
  writes: BatchCellWrite[],
  skipIfFormula = true
): { xml: string; writtenRefs: Set<string>; formulaSkippedRefs: Set<string> } {
  const writtenRefs = new Set<string>();
  const formulaSkippedRefs = new Set<string>();
  if (writes.length === 0) {
    return { xml: sheetXml, writtenRefs, formulaSkippedRefs };
  }

  const writesByRow = new Map<number, BatchCellWrite[]>();
  for (const w of writes) {
    let arr = writesByRow.get(w.row);
    if (!arr) {
      arr = [];
      writesByRow.set(w.row, arr);
    }
    arr.push(w);
  }
  const sortedTargetRows = Array.from(writesByRow.keys()).sort((a, b) => a - b);

  const sdMatch = /(<sheetData\b[^>]*>)([\s\S]*?)(<\/sheetData>)/i.exec(sheetXml);
  if (sdMatch) {
    const innerSd = sdMatch[2];
    const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/gi;
    const parts: string[] = [];
    let cursor = 0;
    let tIdx = 0;
    let rm: RegExpExecArray | null;

    while ((rm = rowRe.exec(innerSd)) !== null) {
      const rMatch = rm[1].match(/\br="(\d+)"/i);
      const rNum = rMatch ? parseInt(rMatch[1], 10) : -1;

      if (rm.index > cursor) {
        parts.push(innerSd.slice(cursor, rm.index));
      }

      if (rNum > 0) {
        while (tIdx < sortedTargetRows.length && sortedTargetRows[tIdx] < rNum) {
          const newR = sortedTargetRows[tIdx++];
          const rWrites = [...(writesByRow.get(newR) ?? [])].sort((a, b) => a.col - b.col);
          const cellsXml = rWrites
            .map((w) => {
              writtenRefs.add(w.cellRef);
              return buildCellXml(w.cellRef, w.value, w.preferredStyle);
            })
            .join("");
          parts.push(`<row r="${newR}">${cellsXml}</row>`);
        }

        if (tIdx < sortedTargetRows.length && sortedTargetRows[tIdx] === rNum) {
          tIdx += 1;
          const rWrites = writesByRow.get(rNum) ?? [];
          const nextInner = updateRowInnerWithWrites(
            rm[2] || "",
            rWrites,
            skipIfFormula,
            writtenRefs,
            formulaSkippedRefs
          );
          parts.push(`<row${rm[1]}>${nextInner}</row>`);
        } else {
          parts.push(rm[0]);
        }
      } else {
        parts.push(rm[0]);
      }
      cursor = rm.index + rm[0].length;
    }

    if (cursor < innerSd.length) {
      parts.push(innerSd.slice(cursor));
    }

    while (tIdx < sortedTargetRows.length) {
      const newR = sortedTargetRows[tIdx++];
      const rWrites = [...(writesByRow.get(newR) ?? [])].sort((a, b) => a.col - b.col);
      const cellsXml = rWrites
        .map((w) => {
          writtenRefs.add(w.cellRef);
          return buildCellXml(w.cellRef, w.value, w.preferredStyle);
        })
        .join("");
      parts.push(`<row r="${newR}">${cellsXml}</row>`);
    }

    return {
      xml:
        sheetXml.slice(0, sdMatch.index) +
        sdMatch[1] +
        parts.join("") +
        sdMatch[3] +
        sheetXml.slice(sdMatch.index + sdMatch[0].length),
      writtenRefs,
      formulaSkippedRefs,
    };
  }

  const emptySdMatch = /<sheetData\b[^>]*\/>/i.exec(sheetXml);
  if (emptySdMatch) {
    const rowsXml = sortedTargetRows
      .map((newR) => {
        const rWrites = [...(writesByRow.get(newR) ?? [])].sort((a, b) => a.col - b.col);
        const cellsXml = rWrites
          .map((w) => {
            writtenRefs.add(w.cellRef);
            return buildCellXml(w.cellRef, w.value, w.preferredStyle);
          })
          .join("");
        return `<row r="${newR}">${cellsXml}</row>`;
      })
      .join("");
    return {
      xml:
        sheetXml.slice(0, emptySdMatch.index) +
        `<sheetData>${rowsXml}</sheetData>` +
        sheetXml.slice(emptySdMatch.index + emptySdMatch[0].length),
      writtenRefs,
      formulaSkippedRefs,
    };
  }

  return { xml: sheetXml, writtenRefs, formulaSkippedRefs };
}

/**
 * Expands the worksheet's <dimension ref="A1:Z10"/> tag if newly written row/column exceeds it.
 */
function expandWorksheetDimension(sheetXml: string, maxCol: number, maxRow: number): string {
  const dimRe = /<dimension\b[^>]*\bref="([A-Z]+\d+)(?::([A-Z]+\d+))?"[^>]*\/>/i;
  const m = dimRe.exec(sheetXml);
  if (!m) return sheetXml;
  const startRef = m[1];
  const endRef = m[2] || m[1];
  const endPos = parseCellRef(endRef);
  const nextCol = Math.max(endPos.col, maxCol);
  const nextRow = Math.max(endPos.row, maxRow);
  const nextEnd = `${columnIndexToLetter(nextCol)}${nextRow}`;
  const nextRange = `${startRef}:${nextEnd}`;
  return sheetXml.replace(dimRe, (full) => full.replace(`ref="${m[2] ? `${m[1]}:${m[2]}` : m[1]}"`, `ref="${nextRange}"`));
}

/**
 * Ensures Excel recalculates all formulas across untouched linked form sheets on open.
 */
function enableFullCalcOnLoad(workbookXml: string): string {
  let out = workbookXml;
  if (/<calcPr\b[^>]*\bfullCalcOnLoad=/i.test(out)) {
    out = out.replace(/fullCalcOnLoad="[^"]*"/i, 'fullCalcOnLoad="1"');
  } else if (/<calcPr\b[^>]*\/?>/i.test(out)) {
    out = out.replace(/<calcPr\b([^>]*?)(\/?)>/i, '<calcPr$1 fullCalcOnLoad="1"$2>');
  } else {
    return out.replace(/<\/((?:[a-z0-9_]+:)?workbook)>/i, '<calcPr fullCalcOnLoad="1" forceFullCalc="1"/></$1>');
  }
  if (/<calcPr\b[^>]*\bforceFullCalc=/i.test(out)) {
    out = out.replace(/forceFullCalc="[^"]*"/i, 'forceFullCalc="1"');
  } else if (/<calcPr\b[^>]*\/?>/i.test(out)) {
    out = out.replace(/<calcPr\b([^>]*?)(\/?)>/i, '<calcPr$1 forceFullCalc="1"$2>');
  }
  return out;
}

/**
 * Strips stale cached `<v>` results (and cached `t="str"` / `t="b"` / `t="e"`) from Form-sheet
 * formula cells that reference ANY dirty sheet (direct formulas, shared formulas via `si`, and
 * 2-hop transitive chains like Data -> Helper -> Form). Keeps `<f>` formulas, styles, borders,
 * widths, heights, drawings, and print areas completely untouched while ensuring Excel/WPS/SheetJS
 * recompute fresh values instead of showing old customer caches.
 */
function buildSheetRefRegex(sheetNames: Iterable<string>): RegExp | null {
  const escapedList: string[] = [];
  for (const name of sheetNames) {
    if (!name) continue;
    const escPlain = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const escQuoted = name.replace(/'/g, "''").replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    escapedList.push(`'${escQuoted}'!`);
    if (escQuoted !== escPlain || !/\s/.test(name)) {
      escapedList.push(`${escPlain}!`);
    }
  }
  if (escapedList.length === 0) return null;
  return new RegExp(`(?:${escapedList.join("|")})`, "i");
}

function clearStaleMasterFormulaCaches(
  sheetXml: string,
  dirtySheetNames: Iterable<string> | string,
  clearAllFormulas = false
): { xml: string; cleared: number } {
  if (!sheetXml.includes("<f")) return { xml: sheetXml, cleared: 0 };
  const names = typeof dirtySheetNames === "string" ? [dirtySheetNames] : Array.from(dirtySheetNames);
  const refRe = clearAllFormulas ? null : buildSheetRefRegex(names);
  if (!clearAllFormulas && !refRe) return { xml: sheetXml, cleared: 0 };

  // First pass: collect shared formula group IDs (si="...") whose master formula references a dirty sheet
  const dirtySharedIds = new Set<string>();
  if (!clearAllFormulas && refRe) {
    const fTagRe = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/gi;
    let fm: RegExpExecArray | null;
    while ((fm = fTagRe.exec(sheetXml)) !== null) {
      const fAttrs = fm[1] || "";
      const decodedExpr = decodeXmlEntities(fm[2] || "");
      if (!decodedExpr || !refRe.test(decodedExpr)) continue;
      if (/\bt="shared"/i.test(fAttrs)) {
        const siMatch = /\bsi="([^"]+)"/i.exec(fAttrs);
        if (siMatch) dirtySharedIds.add(siMatch[1]);
      }
    }
  }

  let cleared = 0;
  const xml = sheetXml.replace(
    /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/gi,
    (full, attrs: string, inner?: string) => {
      if (!inner) return full;
      const fOpenMatch = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/i.exec(inner);
      if (!fOpenMatch) return full;
      if (!clearAllFormulas && refRe) {
        const fAttrs = fOpenMatch[1] || "";
        const fBody = fOpenMatch[2] || "";
        const isDirectHit = Boolean(fBody && refRe.test(decodeXmlEntities(fBody)));
        const siMatch = /\bsi="([^"]+)"/i.exec(fAttrs);
        const isSharedHit = Boolean(siMatch && /\bt="shared"/i.test(fAttrs) && dirtySharedIds.has(siMatch[1]));
        if (!isDirectHit && !isSharedHit) return full;
      }
      if (!/<v\b/i.test(inner)) return full;
      const nextInner = inner.replace(/<v\b[^>]*>[\s\S]*?<\/v>|<v\b[^>]*\/>/gi, "");
      const nextAttrs = attrs.replace(/\s+t="(?:str|inlineStr|s|b|e)"/gi, "");
      cleared += 1;
      return `<c${nextAttrs}>${nextInner}</c>`;
    }
  );

  return { xml, cleared };
}

const XML_ENTITY_MAP: Record<string, string> = {
  "&amp;": "&",
  "&lt;": "<",
  "&gt;": ">",
  "&quot;": '"',
  "&apos;": "'",
};

function decodeXmlEntities(text: string): string {
  return text
    .replace(/_x000[da]_/gi, "\n")
    .replace(/_x0009_/gi, " ")
    .replace(/&#x([0-9a-fA-F]+);/g, (_m, hex) => {
      const code = parseInt(hex, 16);
      return Number.isFinite(code) ? String.fromCodePoint(code) : _m;
    })
    .replace(/&#(\d+);/g, (_m, dec) => {
      const code = parseInt(dec, 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : _m;
    })
    .replace(/&(amp|lt|gt|quot|apos);/g, (m) => XML_ENTITY_MAP[m] ?? m);
}

/**
 * Builds a fast lookup of sharedStrings so we can match existing row values when updating.
 */
async function readSharedStrings(zip: JSZip): Promise<string[]> {
  const sstXml = await zip.file("xl/sharedStrings.xml")?.async("string");
  if (!sstXml) return [];
  const items: string[] = [];
  const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/gi;
  let m: RegExpExecArray | null;
  while ((m = siRe.exec(sstXml)) !== null) {
    const tParts = m[1].match(/<t[^>]*>([\s\S]*?)<\/t>/gi) ?? [];
    const text = decodeXmlEntities(
      tParts.map((tp) => tp.replace(/<\/?t[^>]*>/gi, "")).join("")
    );
    items.push(text);
  }
  return items;
}

function findLastDataRow(sheetXml: string, headerRow: number, allowedCols?: Set<number>): number {
  const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/gi;
  let lastData = headerRow;
  let m: RegExpExecArray | null;
  while ((m = rowRe.exec(sheetXml)) !== null) {
    if (!m[2]) continue;
    const rMatch = m[1].match(/\br="(\d+)"/i);
    if (!rMatch) continue;
    const rNum = parseInt(rMatch[1], 10);
    if (rNum <= headerRow) continue;
    const inner = m[2];
    if (!inner.includes("<v>") && !inner.includes("<t")) continue;
    const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/gi;
    let cm: RegExpExecArray | null;
    let hasValue = false;
    while ((cm = cellRe.exec(inner)) !== null) {
      const attrs = cm[1];
      const body = cm[2];
      if (!body) continue;
      const rMatch = attrs.match(/\br="([A-Z]+)\d+"/i);
      if (!rMatch) continue;
      const cIdx = colLettersToIndex(rMatch[1].toUpperCase());
      if (allowedCols && allowedCols.size > 0 && !allowedCols.has(cIdx)) continue;
      if (/<f\b/i.test(body)) continue;
      const vMatch = body.match(/<v>([\s\S]*?)<\/v>/i);
      const tMatch = body.match(/<t[^>]*>([\s\S]*?)<\/t>/i);
      const txt = ((vMatch?.[1] ?? "") + (tMatch?.[1] ?? "")).trim();
      if (txt !== "") {
        hasValue = true;
        break;
      }
    }
    if (hasValue && rNum > lastData) {
      lastData = rNum;
    }
  }
  return lastData;
}

function getPlainCellValue(cellXml: string, sharedStrings: string[]): string {
  const isShared = /\bt="s"/i.test(cellXml);
  if (isShared) {
    const vMatch = cellXml.match(/<v>(\d+)<\/v>/i);
    if (vMatch) return (sharedStrings[parseInt(vMatch[1], 10)] ?? "").replace(/_x000[da]_/gi, " ").trim();
  }
  const tMatch = cellXml.match(/<t[^>]*>([\s\S]*?)<\/t>/i);
  if (tMatch) {
    return decodeXmlEntities(tMatch[1]).replace(/\s+/g, " ").trim();
  }
  const vMatch = cellXml.match(/<v>([\s\S]*?)<\/v>/i);
  return vMatch ? decodeXmlEntities(vMatch[1]).trim() : "";
}

/**
 * Parses an inline "Label: Value" cell such as "CNIC: 35202-1234567-1" or "Title of Account:".
 * Ignores URLs (http:/https:), clock times (12:30), or overly long sentences.
 */
export function parseInlineLabelValueCell(
  rawText: string
): { label: string; separator: string; value: string } | null {
  if (!rawText.includes(":") && !rawText.includes("：") && !rawText.includes("=")) return null;
  const text = rawText.replace(/\u00A0/g, " ").trim();
  if (!text || text.length < 3 || text.length > 180) return null;
  if (/^https?:\/\//i.test(text)) return null;

  const m = text.match(/^([^:=：\n]{2,52}?)(\s*[:：=])\s*(.*)$/);
  if (!m) return null;

  const label = m[1].trim();
  const separator = m[2];
  const value = (m[3] || "").trim();

  // Skip bare times like "10:30" or pure numeric labels
  if (/^[\d.,/\-+\s]+$/.test(label)) return null;
  if (separator.trim() === ":" && /^\d{1,2}$/.test(label) && /^\d{2}/.test(value)) return null;

  return { label, separator, value };
}

const EMPTY_SYNS_SENTINEL: CustomSynonymEntry[] = [];
const safeLabelMatchCache = new WeakMap<
  SheetTemplate,
  WeakMap<CustomSynonymEntry[], Map<string, { fieldKey: string; confidence: number; reason: string } | null>>
>();

/**
 * Matches a cell label text to the safest template field key using the offline Semantic Brain AI,
 * with strict anti-swap guards (e.g. Father vs Mother, Present vs Permanent, Issue vs Expiry).
 */
function matchLabelToFieldSafe(
  rawLabel: string,
  template: SheetTemplate,
  customSynonyms: CustomSynonymEntry[] = []
): { fieldKey: string; confidence: number; reason: string } | null {
  const cleanLabel = rawLabel.replace(/[:：=?\s]+$/g, "").trim();
  if (!cleanLabel || cleanLabel.length < 2) return null;

  const synKey = customSynonyms.length === 0 ? EMPTY_SYNS_SENTINEL : customSynonyms;
  let tplMap = safeLabelMatchCache.get(template);
  if (!tplMap) {
    tplMap = new WeakMap();
    safeLabelMatchCache.set(template, tplMap);
  }
  let lblMap = tplMap.get(synKey);
  if (!lblMap) {
    lblMap = new Map();
    tplMap.set(synKey, lblMap);
  }
  const cached = lblMap.get(cleanLabel);
  if (cached !== undefined) return cached;

  let best: { fieldKey: string; confidence: number; reason: string } | null = null;
  const normClean = normalizeForMatching(cleanLabel)
    .replace(/[^a-z0-9\u0600-\u06ff\s/]/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  // Strategy 1: Exact normalized match (EN/UR) against field label, key, anchors, or custom synonyms
  if (normClean) {
    for (const syn of customSynonyms) {
      const normPhrase = normalizeForMatching(syn.phrase)
        .replace(/[^a-z0-9\u0600-\u06ff\s/]/g, " ")
        .replace(/\s+/g, " ")
        .trim();
      if (normPhrase && normPhrase === normClean) {
        const hit = {
          fieldKey: syn.targetKey,
          confidence: applyAntiSwapPenalty(cleanLabel, syn.targetKey, 99),
          reason: `Learned synonym exact match "${syn.phrase}"`,
        };
        if (hit.confidence >= 80 && hit.confidence > (best?.confidence ?? 0)) {
          best = hit;
        }
      }
    }
    if (!best) {
      for (const field of template.fields) {
        const candidates = [field.label, field.key.replace(/_/g, " "), ...field.anchors];
        for (const cand of candidates) {
          const normCand = normalizeForMatching(cand)
            .replace(/[^a-z0-9\u0600-\u06ff\s/]/g, " ")
            .replace(/\s+/g, " ")
            .trim();
          if (normCand && normCand === normClean) {
            const score = applyAntiSwapPenalty(cleanLabel, field.key, 99);
            if (score > (best?.confidence ?? 0)) {
              best = {
                fieldKey: field.key,
                confidence: score,
                reason: `Exact label match "${cand}"`,
              };
            }
            break;
          }
        }
      }
    }
  }

  // Strategy 2: Offline Semantic Brain scoring with strict anti-swap penalties
  if (!best || best.confidence < 95) {
    for (const field of template.fields) {
      const res = explainFieldToLabel(
        field.key,
        field.label,
        field.anchors,
        cleanLabel,
        customSynonyms,
        "balanced"
      );
      const score = applyAntiSwapPenalty(cleanLabel, field.key, res.score);

      if (score > (best?.confidence ?? 0)) {
        best = { fieldKey: field.key, confidence: score, reason: res.reason };
      }
    }
  }

  const out = best && best.confidence >= 76 ? best : null;
  if (lblMap.size >= 8000) lblMap.clear();
  lblMap.set(cleanLabel, out);
  return out;
}

function findMatchingRowByColumnValue(
  sheetXml: string,
  headerRow: number,
  colIndex: number,
  needleValue: string,
  sharedStrings: string[]
): number | null {
  const needle = needleValue.trim().toLowerCase();
  if (!needle || needle.length < 3) return null;
  const colLetter = columnIndexToLetter(colIndex);
  const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/gi;
  const cellPrefix = new RegExp(`<c\\b[^>]*\\br="${colLetter}\\d+"[^>]*(?:\\/>|>[\\s\\S]*?<\\/c>)`, "i");
  let m: RegExpExecArray | null;
  while ((m = rowRe.exec(sheetXml)) !== null) {
    if (!m[2]) continue;
    const rMatch = m[1].match(/\br="(\d+)"/i);
    if (!rMatch) continue;
    const rNum = parseInt(rMatch[1], 10);
    if (rNum <= headerRow) continue;
    const cm = cellPrefix.exec(m[2]);
    if (!cm || /<f\b/i.test(cm[0])) continue;
    const val = getPlainCellValue(cm[0], sharedStrings).toLowerCase();
    if (val === needle) return rNum;
  }
  return null;
}

export type CellWriteLayoutKind = "table-column" | "inline-label-value" | "row-label-value-pair" | "form-slot";

export interface CellWriteAudit {
  sheetName: string;
  cellRef: string;
  layoutKind: CellWriteLayoutKind;
  matchedLabel: string;
  fieldKey: string;
  previousValue: string;
  newValue: string;
  matchConfidence: number;
  matchReason: string;
  skippedReason?: string;
}

export interface SurgicalFillOptions {
  profile: WorkbookProfile;
  sourceBuffer: ArrayBuffer;
  extractedValues: Record<string, string>;
  /** Subset of field keys the user checked to include. If omitted, includes all mapped keys. */
  selectedFieldKeys?: Set<string>;
  /** "auto" updates existing matching row if found, otherwise appends a new row. */
  mode: "auto" | "append" | "update";
  /** Optional explicit row number to overwrite on update. */
  targetRowOverride?: number;
  /** Explicit opt-in override only; by default Form Sheets stay strictly read-only. */
  allowFormSheetWrites?: boolean;
  /** Optional template + custom synonyms for intelligent Label:Value and multi-pair row cell filling. */
  template?: SheetTemplate;
  customSynonyms?: CustomSynonymEntry[];
  /** When true (default), detects and updates inline "Label: Value" cells and multi-pair "Label | Value" rows inside the Data sheet. */
  enableLabelValueCells?: boolean;
  /** Active account packet type (used to keep remittance/irrelevant cells blank outside Home Remittance). */
  packetType?: AccountPacketType;
  /** Active form sheet names selected for the current packet; columns linked exclusively to inactive forms are skipped. */
  activeFormSheetNames?: Set<string> | null;
  /** Optional learned blocked header <-> fieldKey mappings taught via the Mini Brain Excel Audit. */
  blockedMappings?: BrainBlockedMapping[];
  /** Optional explicit Excel cell references (e.g. "E46") unchecked on the Excel side to preserve untouched. */
  lockedExcelCellRefs?: Set<string>;
  /** Optional explicit cell references (e.g. "E46") unchecked independently on the PDF side for shared keys. */
  excludedPdfCellRefs?: Set<string>;
}

export interface SurgicalFillResult {
  buffer: ArrayBuffer;
  fileName: string;
  sheetName: string;
  mode: "append" | "update";
  rowNumber: number;
  updatedCells: number;
  inlineLabelCellsUpdated: number;
  pairSlotsUpdated: number;
  formCellsUpdated: number;
  untouchedSheets: string[];
  writtenChanges: CellWriteAudit[];
  skippedCells: CellWriteAudit[];
}

/**
 * Inspects every Form sheet's formulas to find the primary Data row they pull from
 * (e.g. `=Data!B2`, `=Data!$C$2`, `INDEX(Data!..., 2)`). Filling that exact row when
 * generating a single-customer form packet guarantees every Excel form updates with ONLY
 * the selected customer instead of leaving an old customer visible on row 2.
 */
const primaryFormulaRowCache = new WeakMap<ArrayBuffer, Map<string, Promise<number | null>>>();

/**
 * Inspects every Form sheet's formulas to find the primary Data row they pull from
 * (e.g. `=Data!B2`, `=Data!$C$2`, `INDEX(Data!..., 2)`). Cached per immutable buffer + profile.
 */
export async function detectPrimaryFormulaSourceRow(
  sourceBuffer: ArrayBuffer,
  profile: WorkbookProfile
): Promise<number | null> {
  const masterName = profile.masterSheetName;
  if (!masterName) return null;
  const sig = `${profile.id}\0${masterName}\0${profile.headerRow}\0${profile.sheets.length}`;
  let perSig = primaryFormulaRowCache.get(sourceBuffer);
  if (!perSig) {
    perSig = new Map();
    primaryFormulaRowCache.set(sourceBuffer, perSig);
  }
  const cached = perSig.get(sig);
  if (cached) return cached;

  const workPromise = (async (): Promise<number | null> => {
    const escaped = masterName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const directRe = new RegExp(`(?:'${escaped}'|${escaped})!\\$?[A-Z]+\\$?(\\d+)`, "gi");
    const indexRe = new RegExp(
      `INDEX\\s*\\(\\s*(?:'${escaped}'|${escaped})!\\$?[A-Z]+(?:\\$\\d+)?\\s*:\\s*\\$?[A-Z]+(?:\\$\\d+)?\\s*,\\s*(\\d+)`,
      "gi"
    );

    const counts = new Map<number, number>();
    const bump = (rowNum: number) => {
      if (!Number.isFinite(rowNum) || rowNum <= profile.headerRow) return;
      counts.set(rowNum, (counts.get(rowNum) ?? 0) + 1);
    };

    try {
      const zip = await JSZip.loadAsync(sourceBuffer.slice(0));
      const formSheets = profile.sheets.filter((s) => s.name !== masterName);
      for (const sh of formSheets) {
        const xml = await zip.file(sh.xmlPath)?.async("string");
        if (!xml || !xml.includes("<f")) continue;
        const formulaRe = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/gi;
        let fm: RegExpExecArray | null;
        while ((fm = formulaRe.exec(xml)) !== null) {
          if (!fm[2]) continue;
          const expr = decodeXmlEntities(fm[2]);
          if (!expr.includes("!")) continue;
          let m: RegExpExecArray | null;
          directRe.lastIndex = 0;
          while ((m = directRe.exec(expr)) !== null) {
            bump(parseInt(m[1], 10));
          }
          indexRe.lastIndex = 0;
          while ((m = indexRe.exec(expr)) !== null) {
            bump(parseInt(m[1], 10));
          }
        }
      }
    } catch {
      return null;
    }

    let bestRow: number | null = null;
    let bestCount = 0;
    for (const [r, cnt] of counts.entries()) {
      if (cnt > bestCount) {
        bestCount = cnt;
        bestRow = r;
      }
    }
    return bestCount >= 1 ? bestRow : null;
  })();

  perSig.set(sig, workPromise);
  return workPromise;
}

/**
 * Surgically fills the user's real banking Excel workbook (.xlsx) using JSZip:
 * - Updates ONLY the Master Data Sheet XML (table columns + inline "Label: Value" cells + multi-pair "Label | Value" rows)
 * - Leaves EVERY OTHER sheet, formula, logo, drawing, border, column width, print area, pageSetup, and style byte-for-byte untouched!
 * - Preserves cell formatting from the existing/previous row
 * - Protects all formula cells from overwriting
 * - Sets fullCalcOnLoad="1" so linked Form Sheets recalculate immediately when opened in Excel
 */
const yieldUi = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

const PRESERVE_WHEN_EMPTY_ON_UPDATE = new Set<string>([
  "branch",
  "branch_code",
  "branch_name",
  "currency",
  "opening_officer",
  "opening_date",
]);

export { cleanAddressText, splitAddressIntoTwoLines } from "./validation";

function isBranchCodeHeader(norm: string): boolean {
  if (/\bname\b/i.test(norm) && !/\bcode\b|\bcd\b/i.test(norm)) return false;
  if (/\b(branch|br\.?)\s*(code|cd|no\.?|number|#)\b/i.test(norm) && !/\bname\b/i.test(norm)) {
    return true;
  }
  if (/^(br\.?\s*code|branch\s*code|branch\s*cd|br\.?\s*cd|code\s*of\s*branch)$/i.test(norm)) {
    return true;
  }
  return false;
}

function isBranchNameHeader(norm: string): boolean {
  if (/\b(code|cd|no\.?|number|#)\b/i.test(norm) && !/\bname\b/i.test(norm)) return false;
  if (/\b(address|adress|addr|phone|tel|contact|email|city|manager|officer)\b/i.test(norm)) return false;
  if (/\b(branch|br\.?)\s*name\b|\bname\s+of\s+(the\s+)?branch\b|\bopening\s+branch\b/i.test(norm) && !/\b(code|cd)\b/i.test(norm)) {
    return true;
  }
  return false;
}

function isBareBranchHeader(norm: string): boolean {
  return /^(branch|br\.?|برانچ|برنچ)\s*[:\-]?$/i.test(norm);
}

function isOpeningDateHeader(norm: string): boolean {
  return isOpeningDateLabel(norm);
}

function isAccountTitleHeader(norm: string): boolean {
  return isAccountTitleLabel(norm);
}

function getFieldWriteSlotToken(header: string, fieldKey: string): string {
  const norm = header.replace(/[\s\u00A0]+/g, " ").trim().toLowerCase();
  if (isPresentAddressLine1Label(header) || fieldKey === "present_address_1") {
    return `${fieldKey}::line1`;
  }
  if (
    isPresentAddressLine2Label(header) ||
    fieldKey === "present_address_2" ||
    fieldKey === "excel_address_line_2"
  ) {
    return `${fieldKey}::line2`;
  }
  if (isBranchCodeHeader(norm) || fieldKey === "branch_code") {
    return "branch_code";
  }
  if (isBranchNameHeader(norm) || fieldKey === "branch_name") {
    return "branch_name";
  }
  if (isOpeningDateHeader(norm)) {
    return "opening_date";
  }
  if (isAccountTitleHeader(norm)) {
    return "title_of_account";
  }
  return fieldKey;
}

function isNonPresentAddressHeader(norm: string): boolean {
  return /\b(business|bus\.?|company|firm|shop|store|office|work|workplace|employer|factory|commercial|proprietor|permanent|perm\.?|native|branch|bank|registered)\b/i.test(
    norm
  );
}

function isWorkOrOfficeAddressHeader(norm: string): boolean {
  return (
    /\b(business|bus\.?|company|firm|shop|store|office|employer|work|workplace|factory|commercial|proprietor|branch|bank)\b/i.test(
      norm
    ) && /\b(address|adress|addr)\b/i.test(norm)
  );
}

function isHomeOrPermanentAddressHeader(norm: string): boolean {
  return (
    /\b(present|residential|res\.?|current|mailing|correspondence|permanent|perm\.?|home|native)\b/i.test(
      norm
    ) && /\b(address|adress|addr)\b/i.test(norm)
  );
}

function isBankUseOrFooterBanner(text: string, rowNum?: number): boolean {
  const s = text.replace(/\s+/g, " ").trim();
  if (!s || s.length < 6 || s.length > 140) return false;
  if (
    /\b(for\s+bank(\s*['’]s?)?\s+use\s+only|bank\s+use\s+only|office\s+use\s+only|declaration|undertaking|terms\s*(?:&|and)\s*conditions|specimen\s+signature|authorized\s+signator(?:y|ies)|verification\s+by\s+branch|i\/we\s+hereby\s+declare)\b/i.test(
      s
    )
  ) {
    return true;
  }
  // Treat "Note:" as a footer block only when it appears below the upper form header zone
  if (rowNum !== undefined && rowNum >= 6 && /^note\s*:/i.test(s)) {
    return true;
  }
  return false;
}

/**
 * Hard write-time compatibility gate: ensures an extracted value genuinely matches
 * the meaning & entity type of the target Excel slot (e.g., never write city "LAYYAH"
 * into a CNIC cell, never write a street address into City/Email, never write a business
 * name into personal Name-as-per-CNIC).
 */
function isValueCompatibleWithField(fieldKey: string, header: string, rawValue: string): boolean {
  const val = rawValue.trim();
  if (!val) return true;
  const fk = fieldKey.toLowerCase();
  const norm = header.replace(/[\s\u00A0]+/g, " ").trim().toLowerCase();
  const cls = classifyBankingValue(val);

  // CNIC / Identity slots: MUST carry 13 digits (never treat "name_as_per_cnic" as a CNIC number!)
  if (
    fk === "identity_no" ||
    fk === "next_of_kin_cnic" ||
    (fk.endsWith("_cnic") && !fk.includes("name"))
  ) {
    const digits = val.replace(/\D/g, "");
    return digits.length === 13;
  }

  // Branch Code slot: must carry digits, short code length, and NEVER be combined with branch name
  if (fk === "branch_code" || isBranchCodeHeader(norm)) {
    if (hasCombinedBranchCodeAndName(val)) return false;
    if (!/\d/.test(val)) return false;
    if (val.length > 14) return false;
    if (cls.role === "date" || cls.role === "cnic" || cls.role === "email" || cls.role === "mobile") {
      return false;
    }
    return true;
  }

  // Branch Name slot: must NEVER be pure code digits or combined "0452 - Layyah"
  if (fk === "branch_name" || isBranchNameHeader(norm)) {
    if (isPureBranchCode(val) || hasCombinedBranchCodeAndName(val)) return false;
    if (cls.role === "date" || cls.role === "cnic" || cls.role === "email" || cls.role === "mobile") {
      return false;
    }
    return /[A-Za-z\u0600-\u06FF]/.test(val);
  }

  // Header-level hard gates (protects against stale saved workbook profiles with swapped mappedFieldKey)
  if (isOpeningDateHeader(norm)) {
    return parseFlexibleDate(val) !== null;
  }
  if (isAccountTitleHeader(norm)) {
    if (parseFlexibleDate(val) !== null) return false;
    if (/^\d[\d\s\-.,]*$/.test(val)) return false;
    if (cls.role === "date" || cls.role === "cnic" || cls.role === "email" || cls.role === "mobile" || cls.role === "city") {
      return false;
    }
    return true;
  }

  // Date slots: MUST parse as a verified date (or LIFETIME for CNIC expiry)
  if (
    fk === "date_of_birth" ||
    fk === "cnic_issue_date" ||
    fk === "cnic_expiry_date" ||
    fk === "opening_date" ||
    fk.endsWith("_date")
  ) {
    if (fk === "cnic_expiry_date" && /^(life\s*time|lifetime)$/i.test(val)) return true;
    return parseFlexibleDate(val) !== null;
  }

  // Email slot: MUST look like an email address
  if (fk === "email_address" || fk.endsWith("_email")) {
    return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(val);
  }

  // Mobile / Phone slot: MUST be numeric phone length and NOT a CNIC
  if (
    fk === "mobile_no" ||
    fk === "alternate_mobile_no" ||
    fk === "next_of_kin_contact" ||
    fk.endsWith("_mobile") ||
    fk.endsWith("_phone") ||
    fk.endsWith("_contact")
  ) {
    const digits = val.replace(/\D/g, "");
    if (/^\d{5}-\d{7}-\d$/.test(val)) return false;
    return digits.length >= 7 && digits.length <= 15;
  }

  // Gender slot
  if (fk === "gender") {
    return /^(male|female|m|f|transgender|other|مرد|عورت)$/i.test(val);
  }

  // Currency slot
  if (fk === "currency") {
    return /^[A-Z]{3,4}$/i.test(val) || /^(rs\.?|rupees?)$/i.test(val);
  }

  // Country / City / Place of Birth slots: reject CNICs, dates, emails, phones, pure numbers, or full street addresses
  if (
    fk === "present_city" ||
    fk === "permanent_city" ||
    fk === "place_of_birth" ||
    fk === "country_of_birth" ||
    fk === "country_of_residence"
  ) {
    if (cls.role === "cnic" || cls.role === "date" || cls.role === "email" || cls.role === "mobile") return false;
    if (/^\d[\d\s\-.,]*$/.test(val)) return false;
    if (val.length > 38 && /\b(house|plot|street|st\.?|mohallah|colony|road|ave|sector|phase|block)\b/i.test(val)) {
      return false;
    }
    return true;
  }

  // Account Number / CIF slots: reject IBANs, dates, dashed CNICs, cities, emails, status, and non-numeric text
  if (fk === "account_number" || fk === "cif_no") {
    if (cls.role === "city" || cls.role === "email" || cls.role === "date" || cls.role === "status" || cls.role === "category") {
      return false;
    }
    if (/^[A-Z]{2}\d{2}[A-Z0-9]{11,30}$/i.test(val.replace(/\s+/g, ""))) return false;
    if (parseFlexibleDate(val) !== null) return false;
    if (/^\d{5}-\d{7}-\d$/.test(val)) return false;
    const digits = val.replace(/\D/g, "");
    if (digits.length < (fk === "account_number" ? 4 : 3)) return false;
    if (
      fk === "account_number" &&
      /\b(opening|opened|date|dated|status|category|level|mode|mandate|instruction|operating|type|title|officer|branch|iban|swift|bic|ntn|tin|cif|cnic)\b/i.test(
        norm
      ) &&
      !/\b(account|acct|acc|a\/?c)\s*(no|num|number|#)\b/i.test(norm)
    ) {
      return false;
    }
    return true;
  }

  // Name on Debit Card slot: reject YES/NO checkboxes, dates, CNICs, emails, phones, pure numbers, cities
  if (fk === "name_on_debit_card") {
    if (/^(yes|no|y|n|required|not\s*required|n\/?a|none|nil)$/i.test(val)) return false;
    if (
      cls.role === "city" ||
      cls.role === "status" ||
      cls.role === "category" ||
      cls.role === "cnic" ||
      cls.role === "email" ||
      cls.role === "mobile" ||
      cls.role === "date"
    ) {
      return false;
    }
    if (/^\d[\d\s\-.,]*$/.test(val)) return false;
    return true;
  }

  // Address slots: reject bare CNICs, emails, phones, dates, and single-word city-only strings
  if (
    fk === "present_address" ||
    fk === "present_address_1" ||
    fk === "present_address_2" ||
    fk === "permanent_address" ||
    fk === "business_address" ||
    fk === "employer_address"
  ) {
    if (cls.role === "cnic" || cls.role === "email" || cls.role === "mobile" || cls.role === "date") return false;
    if (fk !== "present_address_2" && cls.role === "city" && !/\s/.test(val)) return false;
    return true;
  }

  // Protected person / title / business / employer / designation slots
  const isProtectedTextSlot =
    fk === "designation" ||
    fk === "name_as_per_cnic" ||
    fk === "full_name" ||
    fk === "title_of_account" ||
    fk === "father_husband_name" ||
    fk === "mother_name" ||
    fk === "business_name" ||
    fk === "name_of_business" ||
    fk === "employer_name" ||
    fk === "next_of_kin_name";
  if (isProtectedTextSlot) {
    if (
      cls.role === "city" ||
      cls.role === "status" ||
      cls.role === "category" ||
      cls.role === "cnic" ||
      cls.role === "email" ||
      cls.role === "mobile" ||
      cls.role === "date"
    ) {
      return false;
    }
    if (/^\d[\d\s\-.,]*$/.test(val)) return false;
    if (
      (fk === "name_as_per_cnic" || fk === "full_name" || fk === "father_husband_name" || fk === "mother_name") &&
      cls.role === "business"
    ) {
      return false;
    }
    if (
      /\b(business|company|firm|shop|store|enterprise|employer)\b/i.test(norm) &&
      (fk === "title_of_account" || fk === "name_as_per_cnic" || fk === "full_name")
    ) {
      return false;
    }
  }

  return true;
}

function resolveEffectiveColumnKey(col: AnalyzedSheetInfo["columns"][number]): string {
  const norm = col.header.replace(/[\s\u00A0]+/g, " ").trim().toLowerCase();
  const mapped = col.mappedFieldKey || "";

  // Preserve explicit secondary-section or mandate/relationship mappings so auto-healing never hijacks them
  if (
    /^(remitter_|remittance_|funds_provider_|funds_from$|next_of_kin_relation|mandate_of_account|operating_instructions|mode_of_operation)/.test(
      mapped
    )
  ) {
    return mapped;
  }
  if (/\b(mandate(\s+of\s+account)?|account\s+mandate|mode\s+of\s+operation|operating\s+instructions?)\b/i.test(norm)) {
    return "mandate_of_account";
  }
  if (/^(relationship|relation|rishta)$/i.test(norm)) {
    if (col.section === "Remittance Info" || col.section === "Remittance / Remitter") {
      return "remitter_relationship";
    }
    if (col.section === "Funds Provider Info") {
      return "funds_provider_relation";
    }
    return "next_of_kin_relation";
  }
  if ((col.section === "Remittance Info" || col.section === "Remittance / Remitter") && /^(name|cnic|snic|nic|address|adress|country)$/i.test(norm)) {
    if (/cnic|nic/i.test(norm)) return "remitter_cnic";
    if (/country/i.test(norm)) return "remitter_country";
    if (/^name$/i.test(norm)) return "remitter_name";
    return "remitter_address";
  }
  if (col.section === "Funds Provider Info" && /^(name|cnic|snic|nic|address|adress|mobile|phone|capacity)$/i.test(norm)) {
    if (/cnic|nic/i.test(norm)) return "funds_provider_cnic";
    if (/mobile|phone/i.test(norm)) return "funds_provider_mobile";
    if (/capacity/i.test(norm)) return "funds_provider_capacity";
    if (/^name$/i.test(norm)) return "funds_provider_name";
    return "funds_provider_address";
  }

  // Auto-heal persistent stale saved mappings (e.g. old profiles collapsing branch_code/name into "branch",
  // collapsing Address Line 1/2 into a single present_address, or swapping title_of_account <-> opening_date)
  if (isPresentAddressLine1Label(col.header)) {
    return "present_address_1";
  }
  if (isPresentAddressLine2Label(col.header)) {
    return "present_address_2";
  }
  if (/\bcountry\s+of\s+birth\b|\bbirth\s*country\b/i.test(norm)) {
    return "country_of_birth";
  }
  if (/\bcountry\s+of\s+residence\b|\bresidence\s+country\b|\bcountry\s+of\s+stay\b/i.test(norm)) {
    return "country_of_residence";
  }
  if (/\bname\s+of\s+(?:the\s+)?(?:customer['’]?s?\s+)?(?:business|company|firm|employer)\b|\b(?:business|company|employer)\s+name\b/i.test(norm) && !/\bnature|address|adress\b/i.test(norm)) {
    return "employer_name";
  }
  if (/\bpublic\s*servant|bs\s*grade|\bbps\b/i.test(norm)) {
    return "public_servant_bs_grade";
  }
  if (/\bcmc\b|\bemployee\s*(?:no|num|number|#)\b/i.test(norm)) {
    return "employee_no";
  }
  if (/\bpresent\s+dept|\bplace\s+of\s+posting\b|\bposting\b/i.test(norm)) {
    return "present_department";
  }
  if (isBranchCodeHeader(norm)) {
    return "branch_code";
  }
  if (isBranchNameHeader(norm)) {
    return "branch_name";
  }
  if (isOpeningDateHeader(norm)) {
    return "opening_date";
  }
  if (isAccountTitleHeader(norm)) {
    return "title_of_account";
  }
  if (mapped) return mapped;
  return "";
}

function isBankConstantHeader(header: string): boolean {
  const norm = header.replace(/[\s\u00A0]+/g, " ").trim().toLowerCase();
  return /^((branch|br\.?)(\s*name|\s*code|\s*cd)?|bank\s*name|currency|account\s*opening\s*officer|opening\s*officer|(account\s+|a\/?c\s+)?opening\s*date|dated?|sr\.?\s*no\.?|serial\s*no\.?)$/i.test(
    norm
  );
}

export async function fillWorkbookSurgically(
  opts: SurgicalFillOptions,
  onProgress?: ProgressCallback
): Promise<SurgicalFillResult> {
  const {
    profile,
    sourceBuffer,
    extractedValues,
    selectedFieldKeys,
    mode,
    targetRowOverride,
    template,
    customSynonyms = [],
    enableLabelValueCells = true,
    packetType,
    activeFormSheetNames = null,
    lockedExcelCellRefs,
    excludedPdfCellRefs,
  } = opts;

  const isRemittanceLabel = (lbl: string, fk?: string) =>
    /(e[\s-]*remit|remittance|remitter|home[\s-]*remit)/i.test(lbl) ||
    Boolean(fk && /(remit|remittance|remitter)/i.test(fk));

  const isFundsProviderLabel = (lbl: string, fk?: string) =>
    /\b(funds?\s*provider|in\s+capacity\s+of|funds?\s+from)\b/i.test(lbl) ||
    Boolean(fk && /^(funds_provider_|funds_from$)/i.test(fk));

  const isColumnAllowedForActivePacket = (col: AnalyzedSheetInfo["columns"][number]): boolean => {
    const effKey = resolveEffectiveColumnKey(col);
    const tok = effKey ? getFieldWriteSlotToken(col.header, effKey) : "";
    const explicitlyChecked = Boolean(
      selectedFieldKeys &&
        ((effKey && selectedFieldKeys.has(effKey)) ||
          (tok && selectedFieldKeys.has(tok)) ||
          (col.mappedFieldKey && selectedFieldKeys.has(col.mappedFieldKey)) ||
          ((tok === "branch_code" || tok === "branch_name") && selectedFieldKeys.has("branch")) ||
          (tok.endsWith("::line1") && selectedFieldKeys.has("present_address")) ||
          (tok.endsWith("::line2") &&
            (selectedFieldKeys.has("present_address_2") ||
              selectedFieldKeys.has("excel_address_line_2") ||
              selectedFieldKeys.has("present_address"))))
    );
    // Any Data sheet label explicitly checked by the operator in Step 2 is always allowed to update Excel
    if (explicitlyChecked) return true;

    if (packetType && packetType !== "remittance" && isRemittanceLabel(col.header, effKey || col.mappedFieldKey)) {
      return false;
    }
    if (packetType && packetType !== "joint-minor-eos" && isFundsProviderLabel(col.header, effKey || col.mappedFieldKey)) {
      return false;
    }
    if (
      activeFormSheetNames &&
      activeFormSheetNames.size > 0 &&
      col.referencedByForms &&
      col.referencedByForms.length > 0
    ) {
      const hasActiveForm = col.referencedByForms.some((f) => activeFormSheetNames.has(f));
      if (!hasActiveForm) return false;
    }
    return true;
  };

  onProgress?.({ percent: 8, detail: `Opening ${profile.fileName}...` });
  await yieldUi();
  const zip = await JSZip.loadAsync(sourceBuffer.slice(0));
  const masterSheet: AnalyzedSheetInfo | undefined = profile.sheets.find(
    (s) => s.name === profile.masterSheetName
  );
  if (!masterSheet) {
    throw new Error(`Master sheet "${profile.masterSheetName}" was not found in the workbook.`);
  }

  onProgress?.({ percent: 18, detail: `Reading "${masterSheet.name}"...` });
  let masterXml = await zip.file(masterSheet.xmlPath)?.async("string");
  if (!masterXml) {
    throw new Error(`Worksheet XML "${masterSheet.xmlPath}" is missing.`);
  }

  const sharedStrings = await readSharedStrings(zip);
  const writtenChanges: CellWriteAudit[] = [];
  const skippedCells: CellWriteAudit[] = [];
  const writtenCellRefs = new Set<string>();
  const writtenFieldKeys = new Set<string>();
  const step1MappedFieldKeys = new Set<string>();

  const candidateStep1Cols = masterSheet.columns.filter(
    (c) => Boolean(resolveEffectiveColumnKey(c)) && !c.isFormulaColumn
  );
  const mappedCols = candidateStep1Cols.filter((c) => isColumnAllowedForActivePacket(c));

  const isVerticalKv = masterSheet.layoutKind === "vertical-kv";
  const verticalProtectedRefs = new Set<string>();
  const reservedValueCellsByRow = new Map<number, Set<number>>();
  const reserveValueCell = (row: number, col: number) => {
    let set = reservedValueCellsByRow.get(row);
    if (!set) {
      set = new Set<number>();
      reservedValueCellsByRow.set(row, set);
    }
    set.add(col);
  };

  function resolveIncomingValueForHeader(
    header: string,
    fieldKey: string,
    values: Record<string, string>
  ): string {
    const norm = header.replace(/[\s\u00A0]+/g, " ").trim().toLowerCase();

    // Clean newlines & split Current/Present Address Line 1 / Line 2 (never hijack Business/Permanent/Branch Address!)
    const isAddrLine1 =
      isPresentAddressLine1Label(header) ||
      fieldKey === "present_address_1";
    const isAddrLine2 =
      isPresentAddressLine2Label(header) ||
      fieldKey === "present_address_2" ||
      fieldKey === "excel_address_line_2" ||
      fieldKey === "excel_present_address_line_2";
    if (isAddrLine1 || isAddrLine2) {
      const explicitLine1 = cleanAddressText(
        values.present_address_1 ||
          values.excel_address_line_1 ||
          values.excel_present_address_line_1 ||
          (isAddrLine1 ? values[fieldKey] ?? "" : "")
      );
      const explicitLine2 = cleanAddressText(
        values.present_address_2 ||
          values.excel_address_line_2 ||
          values.excel_present_address_line_2 ||
          (isAddrLine2 && fieldKey !== "present_address" ? values[fieldKey] ?? "" : "")
      );
      const rawPresent = cleanAddressText(
        values.present_address ||
          values.present_address_1 ||
          values.permanent_address ||
          values[fieldKey] ||
          ""
      );
      if (!rawPresent && !explicitLine1 && !explicitLine2) return "";
      const [split1, split2] = splitAddressIntoTwoLines(rawPresent, 52, true);
      if (isAddrLine1) {
        if (explicitLine1) return explicitLine1;
        if (explicitLine2 && rawPresent && !rawPresent.toLowerCase().includes(explicitLine2.toLowerCase())) {
          return rawPresent;
        }
        return split1;
      }
      if (explicitLine2 && explicitLine2 !== rawPresent) {
        return explicitLine2;
      }
      return split2;
    }

    // Strict Branch Code / Branch Name / Bare Branch separation (handles combined strings & stale "branch" mappings)
    if (isBranchCodeHeader(norm) || fieldKey === "branch_code") {
      if (isMappingBlockedByMemory(header, "branch_code", opts.blockedMappings)) return "";
      const directCode = (values[fieldKey] ?? values.branch_code ?? "").trim();
      const splitDirect = directCode ? splitBranchCodeAndName(directCode).code : "";
      const fromBranch = (values.branch ?? "").trim()
        ? splitBranchCodeAndName(values.branch).code
        : "";
      const fromName = (values.branch_name ?? "").trim()
        ? splitBranchCodeAndName(values.branch_name).code
        : "";
      const code = splitDirect || fromBranch || fromName;
      return code && isValueCompatibleWithField("branch_code", header, code) ? code : "";
    }
    if (isBranchNameHeader(norm) || fieldKey === "branch_name") {
      if (isMappingBlockedByMemory(header, "branch_name", opts.blockedMappings)) return "";
      const directName = (values[fieldKey] ?? values.branch_name ?? "").trim();
      const splitDirect = directName ? splitBranchCodeAndName(directName).name : "";
      const fromBranch = (values.branch ?? "").trim()
        ? splitBranchCodeAndName(values.branch).name
        : "";
      const fromCode = (values.branch_code ?? "").trim()
        ? splitBranchCodeAndName(values.branch_code).name
        : "";
      const name = splitDirect || fromBranch || fromCode;
      return name && isValueCompatibleWithField("branch_name", header, name) ? name : "";
    }
    if (isBareBranchHeader(norm) || fieldKey === "branch") {
      if (isMappingBlockedByMemory(header, "branch", opts.blockedMappings)) return "";
      const rawBranch = (values.branch ?? "").trim();
      if (rawBranch) return rawBranch;
      const bCode = (values.branch_code ?? "").trim();
      const bName = (values.branch_name ?? "").trim();
      if (bCode && bName) return `${bCode} - ${bName}`;
      return bName || bCode || "";
    }

    // Strict Opening Date guard (blocks stale title_of_account / account_number profiles from polluting Opening Date)
    if (isOpeningDateHeader(norm)) {
      if (isMappingBlockedByMemory(header, "opening_date", opts.blockedMappings)) return "";
      const dt = (values.opening_date ?? "").trim();
      if (dt && parseFlexibleDate(dt) !== null) return dt;
      const altDt = (values.title_of_account ?? "").trim();
      if (altDt && parseFlexibleDate(altDt) !== null) return altDt;
      return "";
    }

    // Learned Mini Brain block rule: operator taught SheetBridge never to map this header -> fieldKey
    if (isMappingBlockedByMemory(header, fieldKey, opts.blockedMappings)) {
      return "";
    }

    // Final hard anti-swap safety gate before writing ANY value to Excel
    if (applyAntiSwapPenalty(header, fieldKey, 100) < 60) {
      return "";
    }

    // Never allow business/employer name headers to receive customer personal name or account title
    const isBusinessNameHeader =
      /\b(business|company|firm|shop|store|enterprise|employer)\b/i.test(norm) &&
      !/\b(address|adress|nature|type|phone|contact|email|income)\b/i.test(norm);
    if (
      isBusinessNameHeader &&
      (fieldKey === "title_of_account" ||
        fieldKey === "name_as_per_cnic" ||
        fieldKey === "full_name")
    ) {
      return "";
    }

    // Hard bidirectional Address separation: NEVER mix Business/Office/Employer/Workplace Address with Present/Permanent Address
    const fkLow = fieldKey.toLowerCase();
    const fkIsWorkAddr = /(business|bus|company|firm|shop|store|office|employer|work|workplace|factory|commercial|branch).*address/i.test(fkLow);
    const fkIsHomeOrPermAddr =
      fkLow === "present_address" ||
      fkLow === "permanent_address" ||
      fkLow === "present_address_1" ||
      fkLow === "present_address_2";
    if (isWorkOrOfficeAddressHeader(norm) && fkIsHomeOrPermAddr) {
      return "";
    }
    if (isHomeOrPermanentAddressHeader(norm) && !isWorkOrOfficeAddressHeader(norm) && fkIsWorkAddr) {
      return "";
    }
    if (/\b(permanent|perm\.?|native)\b/i.test(norm) && /\b(address|adress|addr)\b/i.test(norm) && fkLow === "present_address") {
      return "";
    }
    if (/\b(present|residential|res\.?|current|mailing|correspondence)\b/i.test(norm) && /\b(address|adress|addr)\b/i.test(norm) && fkLow === "permanent_address") {
      return "";
    }

    // Strict Account Title resolution: checks title_of_account, falls back to applicant personal name
    // Note: "Job Title" maps to designation, NOT title_of_account!
    if (isAccountTitleHeader(norm)) {
      const direct = (values.title_of_account ?? "").trim();
      if (direct && isValueCompatibleWithField("title_of_account", header, direct)) {
        return direct;
      }
      const fallback = (values.name_as_per_cnic ?? "").trim() || (values.full_name ?? "").trim();
      if (fallback && isValueCompatibleWithField("title_of_account", header, fallback)) {
        return fallback;
      }
      return "";
    }
    const isIndividualName =
      (/\b(customer\s+name|applicant\s+name|account\s+holder\s+name|holder\s+name|name\s+as\s+per\s+cnic|full\s+name)\b/i.test(
        norm
      ) ||
        /^name\s*[:\-]?$/i.test(norm)) &&
      !/(father|husband|mother|kin|nominee|branch|bank|employer|company|business|firm|shop|provider|title|officer|manager|product|scheme)/i.test(
        norm
      );
    if (isIndividualName) {
      if (values.name_as_per_cnic?.trim()) {
        const nameVal = values.name_as_per_cnic.trim();
        return isValueCompatibleWithField("name_as_per_cnic", header, nameVal) ? nameVal : "";
      }
      const fallback = fieldKey !== "title_of_account" ? (values[fieldKey] ?? "").trim() : "";
      return isValueCompatibleWithField(fieldKey, header, fallback) ? fallback : "";
    }

    let val = (values[fieldKey] ?? "").trim();
    // Clean fallback between business_address <-> employer_address (never present/permanent!)
    if (!val && (fkLow === "business_address" || (isWorkOrOfficeAddressHeader(norm) && !/\bbranch\b/i.test(norm)))) {
      val = (values.business_address || values.employer_address || "").trim();
    } else if (!val && fkLow === "employer_address") {
      val = (values.employer_address || values.business_address || "").trim();
    }
    if (fieldKey.includes("address") || /\b(address|adress)\b/i.test(norm)) {
      val = cleanAddressText(val);
    }

    // Hard write-time entity & type compatibility check (blocks e.g. city "LAYYAH" into CNIC/Name/Date slots)
    if (val && !isValueCompatibleWithField(fieldKey, header, val)) {
      return "";
    }
    return val;
  }

  // 1) Master Sheet filling: Vertical Key-Value mode OR classic Horizontal Table mode
  let resolvedMode: "append" | "update" = "append";
  let targetRow = 0;
  let updatedCells = 0;
  let inlineLabelCellsUpdated = 0;
  let pairSlotsUpdated = 0;
  let maxColWritten = 0;
  let maxRowWritten = 1;

  if (isVerticalKv) {
    resolvedMode = "update";
    targetRow = 1;
    const totalPairs = Math.max(1, masterSheet.columns.length);

    const targetRowsNeeded = new Set<number>();
    for (const col of masterSheet.columns) {
      const hasInlineValue = Boolean(parseInlineLabelValueCell(col.header)?.value);
      if (col.labelCellAddress) {
        verticalProtectedRefs.add(col.labelCellAddress.toUpperCase());
        if (!hasInlineValue) {
          writtenCellRefs.add(col.labelCellAddress.toUpperCase());
        }
      }
      if (col.valueCellAddress) {
        const upper = col.valueCellAddress.toUpperCase();
        verticalProtectedRefs.add(upper);
        targetRowsNeeded.add(parseCellRef(upper).row);
        if (col.rowNumber && typeof col.valueColIndex === "number") {
          reserveValueCell(col.rowNumber, col.valueColIndex);
        }
      }
    }

    const existingMap = inspectRowsInSheetXml(masterXml, targetRowsNeeded, sharedStrings);
    const step1Writes: BatchCellWrite[] = [];
    const pendingStep1Audits: CellWriteAudit[] = [];

    for (let i = 0; i < masterSheet.columns.length; i++) {
      const col = masterSheet.columns[i];
      if (col.isFormulaColumn || !col.valueCellAddress) continue;

      const cellRef = col.valueCellAddress.toUpperCase();
      const prev = existingMap.get(cellRef);
      if (prev?.isFormula) {
        if (col.mappedFieldKey) {
          skippedCells.push({
            sheetName: masterSheet.name,
            cellRef,
            layoutKind: "row-label-value-pair",
            matchedLabel: col.header,
            fieldKey: col.mappedFieldKey,
            previousValue: prev.value,
            newValue: "",
            matchConfidence: col.confidence || 100,
            matchReason: `Vertical KV label "${col.header}"`,
            skippedReason: "Protected formula cell",
          });
        }
        continue;
      }

      // Hard label-protection guard: NEVER overwrite a cell whose existing text is a banking label!
      // (E.g. stops a misaligned saved profile from overwriting "CNIC" with "LAYYAH".)
      if (prev && prev.value.trim() !== "") {
        const prevTxt = prev.value.trim();
        const prevLooksLikeLabel =
          isSeparatorOnlyText(prevTxt) ||
          /[:：=]\s*$/.test(prevTxt) ||
          (template &&
            prevTxt.length <= 42 &&
            (() => {
              const pCls = classifyBankingValue(prevTxt);
              if (
                pCls.role === "cnic" ||
                pCls.role === "date" ||
                pCls.role === "email" ||
                pCls.role === "mobile" ||
                pCls.role === "city" ||
                pCls.role === "status" ||
                pCls.role === "category" ||
                pCls.role === "numeric"
              ) {
                return false;
              }
              const hit = matchLabelToFieldSafe(prevTxt, template, customSynonyms);
              return Boolean(
                hit &&
                  (hit.reason.startsWith("Exact label match") ||
                    hit.reason.startsWith("Learned synonym exact match"))
              );
            })());
        if (prevLooksLikeLabel) {
          skippedCells.push({
            sheetName: masterSheet.name,
            cellRef,
            layoutKind: "row-label-value-pair",
            matchedLabel: col.header,
            fieldKey: col.mappedFieldKey || "",
            previousValue: prev.value,
            newValue: "",
            matchConfidence: col.confidence || 100,
            matchReason: `Vertical KV label "${col.header}"`,
            skippedReason: `Protected label cell ("${prevTxt}")`,
          });
          continue;
        }
      }

      const effectiveKey = resolveEffectiveColumnKey(col);
      if (!effectiveKey) {
        // Keep unmapped / custom Data sheet cells untouched as-is
        continue;
      }

      const hasInlineValue = Boolean(parseInlineLabelValueCell(col.header)?.value);
      if (hasInlineValue && (!prev || prev.value.trim() === "")) {
        continue;
      }

      const isAllowed = isColumnAllowedForActivePacket(col);
      const slotToken = getFieldWriteSlotToken(col.header, effectiveKey);
      step1MappedFieldKeys.add(slotToken);

      const rawIncoming = isAllowed
        ? resolveIncomingValueForHeader(col.header, effectiveKey, extractedValues)
        : "";
      const isExplicitAddrLine =
        effectiveKey === "present_address_1" ||
        effectiveKey === "present_address_2" ||
        effectiveKey === "excel_address_line_1" ||
        effectiveKey === "excel_address_line_2";
      // Explicit Excel-side checkbox lock: if the user unchecked this specific cell on the Excel side, never touch it!
      if (lockedExcelCellRefs && lockedExcelCellRefs.has(cellRef)) {
        if (prev && prev.value.trim() !== "") {
          skippedCells.push({
            sheetName: masterSheet.name,
            cellRef,
            layoutKind: "row-label-value-pair",
            matchedLabel: col.header,
            fieldKey: effectiveKey,
            previousValue: prev.value,
            newValue: prev.value,
            matchConfidence: col.confidence || 100,
            matchReason: "Locked on Excel side (unchecked)",
            skippedReason: "Locked Excel cell preserved",
          });
        }
        continue;
      }

      const isCheckedByUser =
        !(excludedPdfCellRefs && excludedPdfCellRefs.has(cellRef)) &&
        (!selectedFieldKeys ||
          selectedFieldKeys.has(effectiveKey) ||
          (col.mappedFieldKey ? selectedFieldKeys.has(col.mappedFieldKey) : false) ||
        selectedFieldKeys.has(slotToken) ||
        ((slotToken === "branch_code" || slotToken === "branch_name") &&
          selectedFieldKeys.has("branch")) ||
        (!isExplicitAddrLine &&
          slotToken.endsWith("::line1") &&
          (selectedFieldKeys.has("present_address_1") ||
            selectedFieldKeys.has("excel_address_line_1") ||
            selectedFieldKeys.has("present_address"))) ||
        (!isExplicitAddrLine &&
          slotToken.endsWith("::line2") &&
          (selectedFieldKeys.has("present_address_2") ||
            selectedFieldKeys.has("excel_address_line_2") ||
            selectedFieldKeys.has("present_address"))));

      // If user left a label unchecked/unselected, keep existing Excel sheet value untouched!
      if (!isCheckedByUser) {
        if (prev && prev.value.trim() !== "") {
          skippedCells.push({
            sheetName: masterSheet.name,
            cellRef,
            layoutKind: "row-label-value-pair",
            matchedLabel: col.header,
            fieldKey: effectiveKey,
            previousValue: prev.value,
            newValue: prev.value,
            matchConfidence: col.confidence || 100,
            matchReason: `Preserved existing value (unchecked by user)`,
            skippedReason: "Unchecked label preserved",
          });
        }
        continue;
      }

      const incomingVal = isAllowed ? rawIncoming : "";

      if (incomingVal !== "") {
        if (writtenFieldKeys.has(slotToken)) {
          skippedCells.push({
            sheetName: masterSheet.name,
            cellRef,
            layoutKind: "row-label-value-pair",
            matchedLabel: col.header,
            fieldKey: effectiveKey,
            previousValue: prev?.value ?? "",
            newValue: incomingVal,
            matchConfidence: col.confidence || 90,
            matchReason: `Vertical KV label "${col.header}"`,
            skippedReason: "Duplicate field write prevented",
          });
          continue;
        }
      } else {
        // Fix A: Clear old values on update (except preserved bank defaults when allowed & absent in PDF)
        const preserveDefault =
          (isAllowed &&
            (PRESERVE_WHEN_EMPTY_ON_UPDATE.has(effectiveKey) ||
              PRESERVE_WHEN_EMPTY_ON_UPDATE.has(slotToken))) ||
          isBankConstantHeader(col.header);
        if (preserveDefault || !prev || prev.value.trim() === "") {
          continue;
        }
      }

      if (incomingVal !== "") {
        writtenFieldKeys.add(slotToken);
        if (slotToken !== "branch_code" && slotToken !== "branch_name") {
          writtenFieldKeys.add(effectiveKey);
        }
      }

      const parsedRef = parseCellRef(cellRef);
      step1Writes.push({
        cellRef,
        col: parsedRef.col,
        row: parsedRef.row,
        value: incomingVal,
        preferredStyle: null,
      });
      pendingStep1Audits.push({
        sheetName: masterSheet.name,
        cellRef,
        layoutKind: "row-label-value-pair",
        matchedLabel: col.header,
        fieldKey: effectiveKey,
        previousValue: prev?.value ?? "",
        newValue: incomingVal,
        matchConfidence: col.confidence || 90,
        matchReason:
          incomingVal === ""
            ? `Cleared old value in "${col.header}" → ${cellRef}`
            : `Vertical Data sheet "${col.header}" → ${cellRef}`,
      });
    }

    onProgress?.({
      percent: 45,
      detail: `Writing ${step1Writes.length} vertical Data fields (${totalPairs} mapped)...`,
      current: totalPairs,
      total: totalPairs,
    });

    if (step1Writes.length > 0) {
      const batchRes = applyBatchCellsToSheetXml(masterXml, step1Writes, true);
      masterXml = batchRes.xml;
      for (let idx = 0; idx < step1Writes.length; idx++) {
        const w = step1Writes[idx];
        if (!batchRes.writtenRefs.has(w.cellRef)) continue;
        updatedCells += 1;
        pairSlotsUpdated += 1;
        writtenCellRefs.add(w.cellRef);
        if (w.col > maxColWritten) maxColWritten = w.col;
        if (w.row > maxRowWritten) maxRowWritten = w.row;
        writtenChanges.push(pendingStep1Audits[idx]);
      }
    }
  } else {
    if (targetRowOverride && targetRowOverride > profile.headerRow) {
      targetRow = targetRowOverride;
      resolvedMode = "update";
    } else if (mode === "auto" || mode === "update") {
      const keyCol = masterSheet.columns.find((c) => c.header === profile.matchKeyColumn);
      if (keyCol && keyCol.mappedFieldKey) {
        const needle = extractedValues[keyCol.mappedFieldKey] ?? "";
        const matchedRow = findMatchingRowByColumnValue(
          masterXml,
          profile.headerRow,
          keyCol.index,
          needle,
          sharedStrings
        );
        if (matchedRow) {
          targetRow = matchedRow;
          resolvedMode = "update";
        }
      }
    }

    if (targetRow === 0) {
      const allMappedColIndices = new Set(masterSheet.columns.map((c) => c.index));
      const lastData = findLastDataRow(masterXml, profile.headerRow, allMappedColIndices);
      if (mode === "update") {
        targetRow = profile.headerRow + 1;
        resolvedMode = "update";
      } else if (mode === "auto" && lastData <= profile.headerRow + 1) {
        // Single-customer horizontal Data sheet (Row header+1): replace existing customer row on auto fill
        // instead of appending below it and leaving old customer data in linked Form formulas!
        targetRow = profile.headerRow + 1;
        resolvedMode = lastData === profile.headerRow + 1 ? "update" : "append";
      } else {
        targetRow = lastData + 1;
        resolvedMode = "append";
      }
    }

    const styleSourceRow = Math.max(profile.headerRow + 1, targetRow - 1);
    maxRowWritten = targetRow;
    const colsForLoop =
      resolvedMode === "update"
        ? masterSheet.columns.filter((c) => !c.isFormulaColumn)
        : mappedCols;
    const totalCols = Math.max(1, colsForLoop.length);

    const rowsToInspect = new Set<number>([targetRow]);
    if (resolvedMode === "append") rowsToInspect.add(styleSourceRow);
    const existingMap = inspectRowsInSheetXml(masterXml, rowsToInspect, sharedStrings);

    const step1Writes: BatchCellWrite[] = [];
    const pendingStep1Audits: CellWriteAudit[] = [];

    for (let i = 0; i < colsForLoop.length; i++) {
      const col = colsForLoop[i];
      const cellRef = `${col.letter}${targetRow}`;
      const prev = existingMap.get(cellRef);
      if (prev?.isFormula) {
        if (col.mappedFieldKey) {
          skippedCells.push({
            sheetName: masterSheet.name,
            cellRef,
            layoutKind: "table-column",
            matchedLabel: col.header,
            fieldKey: col.mappedFieldKey,
            previousValue: prev.value,
            newValue: "",
            matchConfidence: col.confidence || 100,
            matchReason: "Column mapping",
            skippedReason: "Protected formula cell",
          });
        }
        continue;
      }

      const effectiveKey = resolveEffectiveColumnKey(col);
      if (!effectiveKey) {
        // Keep unmapped custom columns untouched
        continue;
      }

      const isAllowed = isColumnAllowedForActivePacket(col);
      const slotToken = getFieldWriteSlotToken(col.header, effectiveKey);
      step1MappedFieldKeys.add(slotToken);

      const rawIncoming = isAllowed
        ? resolveIncomingValueForHeader(col.header, effectiveKey, extractedValues)
        : "";
      const isExplicitAddrLine =
        effectiveKey === "present_address_1" ||
        effectiveKey === "present_address_2" ||
        effectiveKey === "excel_address_line_1" ||
        effectiveKey === "excel_address_line_2";
      // Explicit Excel-side checkbox lock
      if (lockedExcelCellRefs && lockedExcelCellRefs.has(cellRef)) {
        if (prev && prev.value.trim() !== "") {
          skippedCells.push({
            sheetName: masterSheet.name,
            cellRef,
            layoutKind: "table-column",
            matchedLabel: col.header,
            fieldKey: effectiveKey,
            previousValue: prev.value,
            newValue: prev.value,
            matchConfidence: col.confidence || 100,
            matchReason: "Locked on Excel side (unchecked)",
            skippedReason: "Locked Excel cell preserved",
          });
        }
        continue;
      }

      const isCheckedByUser =
        !(excludedPdfCellRefs && excludedPdfCellRefs.has(cellRef)) &&
        (!selectedFieldKeys ||
        selectedFieldKeys.has(effectiveKey) ||
        (col.mappedFieldKey ? selectedFieldKeys.has(col.mappedFieldKey) : false) ||
        selectedFieldKeys.has(slotToken) ||
        ((slotToken === "branch_code" || slotToken === "branch_name") &&
          selectedFieldKeys.has("branch")) ||
        (!isExplicitAddrLine &&
          slotToken.endsWith("::line1") &&
          (selectedFieldKeys.has("present_address_1") ||
            selectedFieldKeys.has("excel_address_line_1") ||
            selectedFieldKeys.has("present_address"))) ||
        (!isExplicitAddrLine &&
          slotToken.endsWith("::line2") &&
          (selectedFieldKeys.has("present_address_2") ||
            selectedFieldKeys.has("excel_address_line_2") ||
            selectedFieldKeys.has("present_address"))));

      if (!isCheckedByUser) {
        if (prev && prev.value.trim() !== "") {
          skippedCells.push({
            sheetName: masterSheet.name,
            cellRef,
            layoutKind: "table-column",
            matchedLabel: col.header,
            fieldKey: effectiveKey,
            previousValue: prev.value,
            newValue: prev.value,
            matchConfidence: col.confidence || 100,
            matchReason: `Preserved existing value (unchecked by user)`,
            skippedReason: "Unchecked column preserved",
          });
        }
        continue;
      }

      const incomingVal = isAllowed ? rawIncoming : "";

      if (incomingVal !== "") {
        if (writtenFieldKeys.has(slotToken)) {
          skippedCells.push({
            sheetName: masterSheet.name,
            cellRef,
            layoutKind: "table-column",
            matchedLabel: col.header,
            fieldKey: effectiveKey,
            previousValue: prev?.value ?? "",
            newValue: incomingVal,
            matchConfidence: col.confidence || 90,
            matchReason: "Column mapping",
            skippedReason: "Duplicate field write prevented",
          });
          continue;
        }
      } else {
        if (resolvedMode !== "update") continue;
        const preserveDefault =
          (isAllowed &&
            (PRESERVE_WHEN_EMPTY_ON_UPDATE.has(effectiveKey) ||
              PRESERVE_WHEN_EMPTY_ON_UPDATE.has(slotToken))) ||
          isBankConstantHeader(col.header);
        if (preserveDefault || !prev || prev.value.trim() === "") {
          continue;
        }
      }

      if (incomingVal !== "") {
        writtenFieldKeys.add(slotToken);
        if (slotToken !== "branch_code" && slotToken !== "branch_name") {
          writtenFieldKeys.add(effectiveKey);
        }
      }

      const inheritedStyle =
        resolvedMode === "append"
          ? existingMap.get(`${col.letter}${styleSourceRow}`)?.style ?? null
          : null;

      step1Writes.push({
        cellRef,
        col: col.index,
        row: targetRow,
        value: incomingVal,
        preferredStyle: inheritedStyle,
      });
      pendingStep1Audits.push({
        sheetName: masterSheet.name,
        cellRef,
        layoutKind: "table-column",
        matchedLabel: col.header,
        fieldKey: effectiveKey,
        previousValue: prev?.value ?? "",
        newValue: incomingVal,
        matchConfidence: col.confidence || 90,
        matchReason:
          incomingVal === ""
            ? `Cleared old value in column "${col.header}"`
            : `Table column "${col.header}"`,
      });
    }

    onProgress?.({
      percent: 45,
      detail: `Writing ${step1Writes.length} columns to row ${targetRow}...`,
      current: totalCols,
      total: totalCols,
    });

    if (step1Writes.length > 0) {
      const batchRes = applyBatchCellsToSheetXml(masterXml, step1Writes, true);
      masterXml = batchRes.xml;
      for (let idx = 0; idx < step1Writes.length; idx++) {
        const w = step1Writes[idx];
        if (!batchRes.writtenRefs.has(w.cellRef)) continue;
        updatedCells += 1;
        writtenCellRefs.add(w.cellRef);
        writtenChanges.push(pendingStep1Audits[idx]);
        if (w.col > maxColWritten) maxColWritten = w.col;
      }
    }
  }

  // 2) Intelligent inline "Label: Value" cells & multiple horizontal "Label | Value" pairs per row inside Data sheet
  if (enableLabelValueCells && template) {
    onProgress?.({ percent: 58, detail: `Checking "${masterSheet.name}" for Label:Value cells...` });
    const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/gi;
    interface ScannedCell {
      row: number;
      col: number;
      ref: string;
      text: string;
      isFormula: boolean;
    }
    const rowCellsMap = new Map<number, ScannedCell[]>();
    let rm: RegExpExecArray | null;
    const isHorizTable = !isVerticalKv && masterSheet.columns.length >= 3;
    while ((rm = rowRe.exec(masterXml)) !== null) {
      if (!rm[2]) continue;
      const rMatch = rm[1].match(/\br="(\d+)"/i);
      if (!rMatch) continue;
      const rNum = parseInt(rMatch[1], 10);
      const inner = rm[2];
      // Fast-skip empty formatting-only rows without regex scanning cells
      if (!inner.includes("<v") && !inner.includes("<t") && !inner.includes("<f")) continue;
      // In multi-column horizontal tables, skip historical customer data rows unless they contain ":"/"=" inline/pair strips
      if (isHorizTable && rNum > profile.headerRow && rNum !== targetRow) {
        if (!inner.includes(":") && !inner.includes("：") && !inner.includes("=")) continue;
      }
      const cells: ScannedCell[] = [];
      const cellScanRe = /<c\b[^>]*\br="([A-Z]+)(\d+)"[^>]*(?:\/>|>([\s\S]*?)<\/c>)/gi;
      let cm: RegExpExecArray | null;
      while ((cm = cellScanRe.exec(inner)) !== null) {
        const ref = `${cm[1].toUpperCase()}${cm[2]}`;
        const col = colLettersToIndex(cm[1].toUpperCase());
        const full = cm[0];
        const isFormula = /<f\b/i.test(full);
        const text = isFormula ? "" : getPlainCellValue(full, sharedStrings);
        cells.push({ row: rNum, col, ref, text, isFormula });
      }
      if (cells.length > 0) rowCellsMap.set(rNum, cells);
    }

    // Parse worksheet merges so we NEVER write inside a label's own merge or another label's merge!
    const sheetMerges = parseWorksheetMergesFromXml(masterXml);

    // Pre-scan all label cells across the ENTIRE sheet and hard-lock them read-only in knownLabelRefs.
    // This guarantees NO value write can ever overwrite another label cell or a cell inside a merged label.
    const knownLabelRefs = new Set<string>();
    const markSpanAsProtectedLabel = (rNum: number, col: number, ref: string) => {
      knownLabelRefs.add(ref);
      const span = sheetMerges.getSpan(rNum, col);
      if (span && span.endRow - span.startRow <= 3) {
        for (let rr = span.startRow; rr <= span.endRow; rr++) {
          for (let cc = span.startCol; cc <= span.endCol; cc++) {
            knownLabelRefs.add(`${columnIndexToLetter(cc)}${rr}`);
          }
        }
      }
    };
    for (const [rNum, cells] of rowCellsMap.entries()) {
      for (const sc of cells) {
        if (sc.isFormula || !sc.text) continue;
        // Don't lock a cell that Step 1 explicitly registered as a value slot (unless it's a Step 1 label cell)
        if (verticalProtectedRefs.has(sc.ref) && !writtenCellRefs.has(sc.ref)) continue;
        const trimmed = sc.text.trim();
        if (!trimmed) continue;
        const inline = parseInlineLabelValueCell(trimmed);
        if (inline && inline.value !== "") continue; // Inline "Label: Value" cells are handled specifically in Step 2a
        if (isSeparatorOnlyText(trimmed)) {
          knownLabelRefs.add(sc.ref);
          continue;
        }
        const endsWithColon = /[:：=]\s*$/.test(trimmed);
        const labelCore = endsWithColon ? trimmed.replace(/[:：=]\s*$/, "").trim() : trimmed;
        if (endsWithColon && labelCore.length >= 2) {
          markSpanAsProtectedLabel(rNum, sc.col, sc.ref);
          continue;
        }
        const maybeLabel = matchLabelToFieldSafe(labelCore, template, customSynonyms);
        if (maybeLabel && maybeLabel.confidence >= 84) {
          markSpanAsProtectedLabel(rNum, sc.col, sc.ref);
        }
      }
    }

    // Strict same-row value cell resolver:
    // 1. Starts strictly right of the label cell's merge span (never inside the merge, never above/below).
    // 2. Steps right once if the immediate cell is a pure visual separator (":", "：", "-", "=", "|").
    // 3. Rejects if the resolved cell is a protected label, inside another label's merge, or holds another label.
    const resolveSameRowValueTarget = (
      rNum: number,
      labelCol: number,
      matchedFieldKey: string,
      byCol: Map<number, ScannedCell>
    ): { col: number; ref: string; existing?: ScannedCell } | null => {
      const labelSpan = sheetMerges.getSpan(rNum, labelCol);
      let candidateCol = (labelSpan && labelSpan.startRow === rNum ? labelSpan.endCol : labelCol) + 1;
      const firstAdj = byCol.get(candidateCol);
      if (firstAdj && !firstAdj.isFormula && isSeparatorOnlyText(firstAdj.text)) {
        candidateCol += 1;
      }

      const candidateRef = `${columnIndexToLetter(candidateCol)}${rNum}`;
      // Never write over a known label cell or separator or a cell inside another label's merge
      if (knownLabelRefs.has(candidateRef)) return null;
      const candSpan = sheetMerges.getSpan(rNum, candidateCol);
      if (candSpan) {
        const anchorRef = `${columnIndexToLetter(candSpan.startCol)}${candSpan.startRow}`;
        // Reject merges that start on a different row or start on a known label cell
        if (candSpan.startRow !== rNum || knownLabelRefs.has(anchorRef)) return null;
      }

      const existing = byCol.get(candidateCol);
      if (existing && !existing.isFormula && existing.text.trim() !== "") {
        const exText = existing.text.trim();
        if (isSeparatorOnlyText(exText) || /[:：=]\s*$/.test(exText)) return null;
        if (parseInlineLabelValueCell(exText)) return null;
        const adjHit = matchLabelToFieldSafe(exText, template, customSynonyms);
        if (adjHit && adjHit.confidence >= 84 && adjHit.fieldKey !== matchedFieldKey) {
          return null;
        }
      }
      return { col: candidateCol, ref: candidateRef, existing };
    };

    const pendingWrites: {
      cellRef: string;
      col: number;
      row: number;
      nextCellText: string;
      audit: CellWriteAudit;
    }[] = [];

    // Track when a row starts a bottom "FOR BANK USE ONLY" / "DECLARATION" / "SPECIMEN SIGNATURE" block
    // so Step 2a and Step 2b never paste stray values into disclaimers or bank-use footers.
    let firstFooterRow = Number.POSITIVE_INFINITY;
    for (const [rNum, cells] of rowCellsMap.entries()) {
      for (const sc of cells) {
        if (!sc.isFormula && isBankUseOrFooterBanner(sc.text, rNum)) {
          if (rNum < firstFooterRow) firstFooterRow = rNum;
        }
      }
    }

    // 2a) Inline "Label: Value" cells anywhere in the Data sheet (only for fields not already mapped/written in Step 1!)
    for (const [rNum, cells] of rowCellsMap.entries()) {
      if (rNum >= firstFooterRow) continue;
      const byCol = new Map(cells.map((c) => [c.col, c]));
      for (const sc of cells) {
        if (sc.isFormula || !sc.text) continue;
        if (writtenCellRefs.has(sc.ref)) continue;

        const inline = parseInlineLabelValueCell(sc.text);
        if (!inline) continue;

        // If cell ends with a bare colon ("Father Name:") and has a valid same-row value slot to its right,
        // let Step 2b fill that value cell cleanly instead of mutating the label!
        if (inline.value === "") {
          const rightSlot = resolveSameRowValueTarget(rNum, sc.col, "", byCol);
          if (rightSlot) continue;
        }

        const hit = matchLabelToFieldSafe(inline.label, template, customSynonyms);
        if (!hit) continue;
        const hitSlotToken = getFieldWriteSlotToken(inline.label, hit.fieldKey);
        if (writtenFieldKeys.has(hitSlotToken) || step1MappedFieldKeys.has(hitSlotToken)) continue;
        if (isMappingBlockedByMemory(inline.label, hit.fieldKey, opts.blockedMappings)) continue;

        if (
          (lockedExcelCellRefs && lockedExcelCellRefs.has(sc.ref)) ||
          (excludedPdfCellRefs && excludedPdfCellRefs.has(sc.ref))
        ) {
          continue;
        }
        const hitIsCheckedByUser =
          !selectedFieldKeys ||
          selectedFieldKeys.has(hit.fieldKey) ||
          selectedFieldKeys.has(hitSlotToken) ||
          ((hitSlotToken === "branch_code" || hitSlotToken === "branch_name") &&
            selectedFieldKeys.has("branch")) ||
          (hitSlotToken.endsWith("::line1") && selectedFieldKeys.has("present_address")) ||
          (hitSlotToken.endsWith("::line2") &&
            (selectedFieldKeys.has("present_address_2") ||
              selectedFieldKeys.has("excel_address_line_2") ||
              selectedFieldKeys.has("present_address")));
        if (!hitIsCheckedByUser) continue;

        const isRemitBlocked =
          !selectedFieldKeys &&
          Boolean(packetType && packetType !== "remittance" && isRemittanceLabel(inline.label, hit.fieldKey));
        const isFpBlocked =
          !selectedFieldKeys &&
          Boolean(packetType && packetType !== "joint-minor-eos" && isFundsProviderLabel(inline.label, hit.fieldKey));
        const rawIncoming = isRemitBlocked || isFpBlocked
          ? ""
          : resolveIncomingValueForHeader(inline.label, hit.fieldKey, extractedValues);
        const incomingVal = !isRemitBlocked && !isFpBlocked ? rawIncoming : "";
        const sepTrimmed = inline.separator.trimEnd();

        if (!incomingVal) {
          // Clear stale inline value on update mode for target row / vertical sheet
          const onTarget = resolvedMode === "update" && (isVerticalKv || rNum === targetRow);
          if (
            !onTarget ||
            !inline.value ||
            PRESERVE_WHEN_EMPTY_ON_UPDATE.has(hit.fieldKey) ||
            PRESERVE_WHEN_EMPTY_ON_UPDATE.has(hitSlotToken)
          ) {
            continue;
          }
          const clearedText = `${inline.label}${sepTrimmed}`;
          if (clearedText === sc.text) continue;
          pendingWrites.push({
            cellRef: sc.ref,
            col: sc.col,
            row: rNum,
            nextCellText: clearedText,
            audit: {
              sheetName: masterSheet.name,
              cellRef: sc.ref,
              layoutKind: "inline-label-value",
              matchedLabel: inline.label,
              fieldKey: hit.fieldKey,
              previousValue: sc.text,
              newValue: clearedText,
              matchConfidence: hit.confidence,
              matchReason: `Cleared inline Label:Value (${hit.reason})`,
            },
          });
          continue;
        }

        writtenFieldKeys.add(hitSlotToken);

        // Preserve exact label prefix + colon spacing from the user's cell
        const nextText = `${inline.label}${sepTrimmed} ${incomingVal}`;
        if (nextText === sc.text) continue;

        pendingWrites.push({
          cellRef: sc.ref,
          col: sc.col,
          row: rNum,
          nextCellText: nextText,
          audit: {
            sheetName: masterSheet.name,
            cellRef: sc.ref,
            layoutKind: "inline-label-value",
            matchedLabel: inline.label,
            fieldKey: hit.fieldKey,
            previousValue: sc.text,
            newValue: nextText,
            matchConfidence: hit.confidence,
            matchReason: `Inline Label:Value (${hit.reason})`,
          },
        });
      }
    }

    // 2b) Multi-strategy "Label | Value" locator across ALL rows, columns, and sections.
    // Runs on simple Col A -> Col B sheets, multi-section scattered forms, AND extra unmapped sections
    // inside Vertical KV sheets (skipping cells already mapped/written in Step 1).
    for (const [rNum, cells] of rowCellsMap.entries()) {
      if (rNum >= firstFooterRow) continue;
      if (masterSheet.columns.length >= 3 && !isVerticalKv && rNum === profile.headerRow) continue;
      // Avoid overwriting historical rows in a multi-row horizontal table unless explicitly targeted
      // or row clearly looks like a form strip with >= 2 colon labels.
      if (isHorizTable && rNum > profile.headerRow && rNum !== targetRow) {
        const colonCount = cells.filter((c) => /[:：]\s*$/.test(c.text.trim()) && !parseInlineLabelValueCell(c.text)?.value).length;
        if (colonCount < 2) continue;
      }

      const byCol = new Map(cells.map((c) => [c.col, c]));
      for (const sc of cells) {
        if (sc.isFormula || !sc.text) continue;
        if (writtenCellRefs.has(sc.ref) || verticalProtectedRefs.has(sc.ref)) continue;
        if (reservedValueCellsByRow.get(rNum)?.has(sc.col)) continue;

        const trimmed = sc.text.trim();
        if (isSeparatorOnlyText(trimmed)) continue;
        // If it already contains "Label: Value" with a non-empty value, handled in 2a
        const maybeInline = parseInlineLabelValueCell(trimmed);
        const endsWithColon = /[:：=]\s*$/.test(trimmed);
        if (maybeInline && maybeInline.value !== "") continue;

        // Avoid heuristic non-colon guesses on structured multi-column Data tables
        if (!endsWithColon && (isHorizTable || (masterSheet.columns.length >= 4 && !isVerticalKv))) continue;
        // Avoid treating a horizontal table header cell as a row-pair label
        if (!isVerticalKv && mappedCols.length > 0 && rNum === profile.headerRow) continue;

        const labelText = endsWithColon ? trimmed.replace(/[:：=]\s*$/, "").trim() : trimmed;
        const hit = matchLabelToFieldSafe(labelText, template, customSynonyms);
        if (!hit || hit.confidence < (endsWithColon ? 76 : 86)) continue;
        const hitSlotToken = getFieldWriteSlotToken(labelText, hit.fieldKey);
        if (writtenFieldKeys.has(hitSlotToken) || step1MappedFieldKeys.has(hitSlotToken)) continue;
        const isCheckedByUser =
          !selectedFieldKeys ||
          selectedFieldKeys.has(hit.fieldKey) ||
          selectedFieldKeys.has(hitSlotToken) ||
          ((hitSlotToken === "branch_code" || hitSlotToken === "branch_name") &&
            selectedFieldKeys.has("branch")) ||
          (hitSlotToken.endsWith("::line1") && selectedFieldKeys.has("present_address")) ||
          (hitSlotToken.endsWith("::line2") &&
            (selectedFieldKeys.has("present_address_2") ||
              selectedFieldKeys.has("excel_address_line_2") ||
              selectedFieldKeys.has("present_address")));
        if (!isCheckedByUser) continue;

        if (isMappingBlockedByMemory(labelText, hit.fieldKey, opts.blockedMappings)) continue;
        if (!selectedFieldKeys && packetType && packetType !== "remittance" && isRemittanceLabel(labelText, hit.fieldKey)) continue;
        if (!selectedFieldKeys && packetType && packetType !== "joint-minor-eos" && isFundsProviderLabel(labelText, hit.fieldKey)) continue;

        const target = resolveSameRowValueTarget(rNum, sc.col, hit.fieldKey, byCol);
        if (!target) continue;
        const { col: targetCol, ref: targetRef, existing: adj } = target;
        if (writtenCellRefs.has(targetRef) || verticalProtectedRefs.has(targetRef)) continue;
        if (
          (lockedExcelCellRefs && lockedExcelCellRefs.has(targetRef)) ||
          (excludedPdfCellRefs && excludedPdfCellRefs.has(targetRef))
        ) {
          continue;
        }

        const rawIncoming = resolveIncomingValueForHeader(labelText, hit.fieldKey, extractedValues);
        const incomingVal = rawIncoming;
        reserveValueCell(rNum, targetCol);

        if (!incomingVal) {
          const onTarget = resolvedMode === "update" && (isVerticalKv || rNum === targetRow);
          if (
            onTarget &&
            adj &&
            !adj.isFormula &&
            adj.text.trim() !== "" &&
            !PRESERVE_WHEN_EMPTY_ON_UPDATE.has(hit.fieldKey) &&
            !PRESERVE_WHEN_EMPTY_ON_UPDATE.has(hitSlotToken)
          ) {
            pendingWrites.push({
              cellRef: targetRef,
              col: targetCol,
              row: rNum,
              nextCellText: "",
              audit: {
                sheetName: masterSheet.name,
                cellRef: targetRef,
                layoutKind: "row-label-value-pair",
                matchedLabel: labelText,
                fieldKey: hit.fieldKey,
                previousValue: adj.text,
                newValue: "",
                matchConfidence: hit.confidence,
                matchReason: `Cleared row pair "${labelText}" → ${targetRef}`,
              },
            });
          }
          continue;
        }

        if (adj?.isFormula) {
          skippedCells.push({
            sheetName: masterSheet.name,
            cellRef: targetRef,
            layoutKind: "row-label-value-pair",
            matchedLabel: labelText,
            fieldKey: hit.fieldKey,
            previousValue: "",
            newValue: incomingVal,
            matchConfidence: hit.confidence,
            matchReason: `Row label "${labelText}"`,
            skippedReason: "Protected formula cell",
          });
          continue;
        }

        writtenFieldKeys.add(hit.fieldKey);
        pendingWrites.push({
          cellRef: targetRef,
          col: targetCol,
          row: rNum,
          nextCellText: incomingVal,
          audit: {
            sheetName: masterSheet.name,
            cellRef: targetRef,
            layoutKind: "row-label-value-pair",
            matchedLabel: labelText,
            fieldKey: hit.fieldKey,
            previousValue: adj?.text ?? "",
            newValue: incomingVal,
            matchConfidence: hit.confidence,
            matchReason: `Row pair "${labelText}" → ${targetRef} (${hit.reason})`,
          },
        });
      }
    }

    const dedupedStep2: typeof pendingWrites = [];
    const step2Seen = new Set<string>();
    for (const pw of pendingWrites) {
      if (writtenCellRefs.has(pw.cellRef) || step2Seen.has(pw.cellRef)) continue;
      step2Seen.add(pw.cellRef);
      dedupedStep2.push(pw);
    }

    if (dedupedStep2.length > 0) {
      const batchRes = applyBatchCellsToSheetXml(
        masterXml,
        dedupedStep2.map((pw) => ({
          cellRef: pw.cellRef,
          col: pw.col,
          row: pw.row,
          value: pw.nextCellText,
          preferredStyle: null,
        })),
        true
      );
      masterXml = batchRes.xml;
      for (const pw of dedupedStep2) {
        if (!batchRes.writtenRefs.has(pw.cellRef)) continue;
        writtenCellRefs.add(pw.cellRef);
        updatedCells += 1;
        if (pw.audit.layoutKind === "inline-label-value") inlineLabelCellsUpdated += 1;
        else if (pw.audit.layoutKind === "row-label-value-pair") pairSlotsUpdated += 1;
        writtenChanges.push(pw.audit);
        if (pw.col > maxColWritten) maxColWritten = pw.col;
        if (pw.row > maxRowWritten) maxRowWritten = pw.row;
      }
    }
  }

  if (updatedCells > 0) {
    masterXml = expandWorksheetDimension(masterXml, maxColWritten, maxRowWritten);
    zip.file(masterSheet.xmlPath, masterXml);
  }

  // Hard read-only lock: Form sheets & other sheets cannot be altered unless explicitly unlocked
  const formSheetsAreLocked = profile.formSheetsReadOnly !== false && !opts.allowFormSheetWrites;
  let formCellsUpdated = 0;
  const touchedPaths = new Set<string>([masterSheet.xmlPath]);

  if (!formSheetsAreLocked && profile.updateFormDirectSlots) {
    for (const sheet of profile.sheets) {
      if (sheet.role !== "form" || sheet.name === masterSheet.name) continue;
      const enabledSlots = sheet.formSlots.filter((sl) => {
        if (!sl.enabled || sl.hasFormula || !sl.suggestedFieldKey) return false;
        if (selectedFieldKeys && !selectedFieldKeys.has(sl.suggestedFieldKey)) return false;
        const val = (extractedValues[sl.suggestedFieldKey] ?? "").trim();
        if (!val) return false;
        return isValueCompatibleWithField(sl.suggestedFieldKey, sl.labelText, val);
      });
      if (enabledSlots.length === 0) continue;

      const formXml = await zip.file(sheet.xmlPath)?.async("string");
      if (!formXml) continue;

      const slotWrites: BatchCellWrite[] = enabledSlots.map((slot) => {
        const refUpper = slot.cellAddress.toUpperCase();
        const parsed = parseCellRef(refUpper);
        return {
          cellRef: refUpper,
          col: parsed.col,
          row: parsed.row,
          value: (extractedValues[slot.suggestedFieldKey] ?? "").trim(),
          preferredStyle: null,
        };
      });

      const batchFormRes = applyBatchCellsToSheetXml(formXml, slotWrites, true);
      if (batchFormRes.writtenRefs.size > 0) {
        zip.file(sheet.xmlPath, batchFormRes.xml);
        touchedPaths.add(sheet.xmlPath);
        for (let idx = 0; idx < enabledSlots.length; idx++) {
          const slot = enabledSlots[idx];
          const w = slotWrites[idx];
          if (!batchFormRes.writtenRefs.has(w.cellRef)) continue;
          formCellsUpdated += 1;
          writtenChanges.push({
            sheetName: sheet.name,
            cellRef: slot.cellAddress,
            layoutKind: "form-slot",
            matchedLabel: slot.labelText,
            fieldKey: slot.suggestedFieldKey,
            previousValue: slot.currentValue,
            newValue: w.value,
            matchConfidence: slot.confidence,
            matchReason: `Direct form slot "${slot.labelText}"`,
          });
        }
      }
    }
  }

  // Strip stale cached formula <v> values on linked Form sheets referencing the updated Master Data Sheet
  // (including shared formulas & 2-hop transitive chains: Data -> Helper -> Form)
  // so Excel/WPS/SheetJS never show old customer text before recalculating.
  if (updatedCells > 0) {
    // Also strip stale cached <v> values on helper formula cells inside the Master Data sheet itself
    // (preserving every <f> formula untouched so Excel recalculates freshly on open).
    const masterAfterXml = await zip.file(masterSheet.xmlPath)?.async("string");
    if (masterAfterXml && masterAfterXml.includes("<f")) {
      const cleanedMaster = clearStaleMasterFormulaCaches(masterAfterXml, [masterSheet.name], true);
      if (cleanedMaster.cleared > 0) {
        zip.file(masterSheet.xmlPath, cleanedMaster.xml);
      }
    }

    const dirtySheets = new Set<string>([masterSheet.name]);
    for (let pass = 0; pass < 2; pass++) {
      let addedDirty = false;
      for (const sheet of profile.sheets) {
        if (sheet.name === masterSheet.name) continue;
        const formXml = await zip.file(sheet.xmlPath)?.async("string");
        if (!formXml || !formXml.includes("<f")) continue;
        const cleaned = clearStaleMasterFormulaCaches(formXml, dirtySheets);
        if (cleaned.cleared > 0) {
          zip.file(sheet.xmlPath, cleaned.xml);
          if (!dirtySheets.has(sheet.name)) {
            dirtySheets.add(sheet.name);
            addedDirty = true;
          }
        }
      }
      if (!addedDirty) break;
    }
  }

  // Ensure Excel recalculates all formulas on untouched linked form sheets on open
  const wbXml = await zip.file("xl/workbook.xml")?.async("string");
  if (wbXml) {
    zip.file("xl/workbook.xml", enableFullCalcOnLoad(wbXml));
  }

  onProgress?.({ percent: 72, detail: "Preserving formulas, print areas & packaging..." });
  await yieldUi();

  const outBuffer = await zip.generateAsync(
    {
      type: "arraybuffer",
      compression: "DEFLATE",
      compressionOptions: { level: 6 },
      platform: "DOS",
    },
    (meta) => {
      onProgress?.({
        percent: 74 + Math.round((meta.percent / 100) * 24),
        detail: `Packaging ${profile.fileName}...`,
      });
    }
  );
  const sigView = new Uint8Array(outBuffer);
  if (sigView.byteLength < 22 || sigView[0] !== 0x50 || sigView[1] !== 0x4b) {
    throw new Error(`Generated workbook "${profile.fileName}" failed ZIP/XLSX integrity check.`);
  }
  onProgress?.({ percent: 100, detail: `Saved ${profile.fileName}` });
  const untouchedSheets = profile.sheets
    .filter((s) => !touchedPaths.has(s.xmlPath))
    .map((s) => s.name);

  return {
    buffer: outBuffer,
    fileName: profile.fileName,
    sheetName: masterSheet.name,
    mode: resolvedMode,
    rowNumber: targetRow,
    updatedCells,
    inlineLabelCellsUpdated,
    pairSlotsUpdated,
    formCellsUpdated,
    untouchedSheets,
    writtenChanges,
    skippedCells,
  };
}

function getLocalDateStamp(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, "0");
  const d = String(now.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

export function getOutputWorkbookFileName(originalFileName: string): string {
  const base = originalFileName.replace(/\.xlsx$/i, "").replace(/_Output_\d{4}-\d{2}-\d{2}$/i, "");
  return `${base}_Output_${getLocalDateStamp()}.xlsx`;
}

export async function downloadExcelBuffer(buffer: ArrayBuffer, fileName: string): Promise<void> {
  const safeName = fileName.toLowerCase().endsWith(".xlsx") ? fileName : `${fileName}.xlsx`;

  if (typeof window !== "undefined") {
    const desktop = (window as unknown as {
      sheetBridgeDesktop?: {
        isElectron?: boolean;
        saveOutputXlsx?: (payload: {
          fileName: string;
          data: Uint8Array;
        }) => Promise<{ saved: boolean; filePath?: string; canceled?: boolean; error?: string }>;
      };
    }).sheetBridgeDesktop;

    if (desktop?.isElectron && typeof desktop.saveOutputXlsx === "function") {
      try {
        const res = await desktop.saveOutputXlsx({
          fileName: safeName,
          data: new Uint8Array(buffer),
        });
        if (res?.saved || res?.canceled) return;
      } catch {
        // Fallback to browser download below
      }
    }
  }

  if (typeof document === "undefined") return;
  const blob = new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = safeName;
  a.style.display = "none";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 15000);
}

export interface ExcelDataCellSnapshot {
  fieldKey: string;
  header: string;
  cellRef: string;
  value: string;
  isFormula: boolean;
  section?: string;
  tracedFormLabels?: string[];
  tracedFormContexts?: import("../types").FormSentenceContext[];
  expectedEntityRole?: import("../types").FormEntityRole;
  aiFormCorrected?: boolean;
  confidence?: number;
}

/**
 * Reads current values from the active Excel Master Data sheet (ordered by Excel layout)
 * so ExtractView can show Excel Data Sheet labels + current Excel cell values side-by-side.
 */
export async function readMasterSheetCurrentValues(
  sourceBuffer: ArrayBuffer,
  profile: WorkbookProfile
): Promise<{
  byKey: Record<string, ExcelDataCellSnapshot>;
  ordered: ExcelDataCellSnapshot[];
  targetRow: number;
}> {
  const masterSheet = profile.sheets.find((s) => s.name === profile.masterSheetName);
  if (!masterSheet) return { byKey: {}, ordered: [], targetRow: profile.headerRow + 1 };

  const zip = await JSZip.loadAsync(sourceBuffer.slice(0));
  const masterXml = await zip.file(masterSheet.xmlPath)?.async("string");
  if (!masterXml) return { byKey: {}, ordered: [], targetRow: profile.headerRow + 1 };

  const sharedStrings = await readSharedStrings(zip);
  const isVerticalKv = masterSheet.layoutKind === "vertical-kv";
  const detectedRow = !isVerticalKv ? await detectPrimaryFormulaSourceRow(sourceBuffer, profile) : null;
  const targetRow = detectedRow || Math.max(2, profile.headerRow + 1);

  const rowsNeeded = new Set<number>();
  if (isVerticalKv) {
    for (const col of masterSheet.columns) {
      if (col.valueCellAddress) rowsNeeded.add(parseCellRef(col.valueCellAddress.toUpperCase()).row);
    }
  } else {
    rowsNeeded.add(targetRow);
  }
  const inspected = inspectRowsInSheetXml(masterXml, rowsNeeded, sharedStrings);
  const byKey: Record<string, ExcelDataCellSnapshot> = {};
  const ordered: ExcelDataCellSnapshot[] = [];

  for (const col of masterSheet.columns) {
    if (col.isFormulaColumn) continue;
    const effectiveKey = resolveEffectiveColumnKey(col);
    if (!effectiveKey) continue;
    const cellRef = isVerticalKv
      ? col.valueCellAddress?.toUpperCase() || ""
      : `${col.letter}${targetRow}`;
    if (!cellRef) continue;

    const rawCell = inspected.get(cellRef);
    let value = decodeXmlEntities(
      (rawCell?.value ?? "")
        .replace(/_x000[da]_/gi, " ")
        .replace(/_x0009_/gi, " ")
        .replace(/\s+/g, " ")
        .trim()
    );
    if (
      value &&
      /^\d{5}(?:\.\d+)?$/.test(value) &&
      /(date|dob|issue|expiry|opening)/i.test(`${col.header} ${effectiveKey}`)
    ) {
      const parsedDt = parseFlexibleDate(value);
      if (parsedDt) value = formatDateDMY(parsedDt);
    }

    const snap: ExcelDataCellSnapshot = {
      fieldKey: effectiveKey,
      header: col.header,
      cellRef,
      value,
      isFormula: Boolean(rawCell?.isFormula),
      section: col.section || classifyFieldSection(effectiveKey, col.header),
      tracedFormLabels: col.tracedFormLabels,
      tracedFormContexts: col.tracedFormContexts,
      expectedEntityRole: col.expectedEntityRole,
      aiFormCorrected: Boolean(col.aiFormCorrected),
      confidence: col.confidence,
    };
    ordered.push(snap);
    if (!byKey[effectiveKey] || (!byKey[effectiveKey].value && value)) {
      byKey[effectiveKey] = snap;
    }
  }

  return { byKey, ordered, targetRow };
}
