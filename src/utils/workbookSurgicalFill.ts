import JSZip from "jszip";
import type {
  AnalyzedSheetInfo,
  CustomSynonymEntry,
  ProgressCallback,
  SheetTemplate,
  WorkbookProfile,
} from "../types";
import { columnIndexToLetter } from "./excelEngine";
import type { AccountPacketType } from "./accountPacketRules";
import { explainFieldToLabel } from "./semanticBrain";
import { applyAntiSwapPenalty } from "./workbookAnalyzer";

function escapeXml(value: string): string {
  return value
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

/**
 * Reads an existing cell tag (if present) inside a row XML snippet, returning its style index & whether it's a formula.
 */
function findCellInRowXml(
  rowInnerXml: string,
  cellRef: string
): { fullMatch: string; start: number; end: number; style: string | null; isFormula: boolean } | null {
  const re = new RegExp(`<c\\b[^>]*\\br="${cellRef}"[^>]*(?:/>|>[\\s\\S]*?</c>)`, "i");
  const match = re.exec(rowInnerXml);
  if (!match) return null;
  const full = match[0];
  const openEnd = full.indexOf(">");
  const openTag = openEnd >= 0 ? full.slice(0, openEnd + 1) : full;
  const sMatch = openTag.match(/\bs="([^"]*)"/i);
  const isFormula = /<f\b/i.test(full);
  return {
    fullMatch: full,
    start: match.index,
    end: match.index + full.length,
    style: sMatch ? sMatch[1] : null,
    isFormula,
  };
}

/**
 * Finds the style attribute (s="...") for a given column on a reference row XML (for inheriting row formatting when appending).
 */
function getStyleFromRow(sheetXml: string, rowNum: number, colIndex: number): string | null {
  const rowRe = new RegExp(`<row\\b[^>]*\\br="${rowNum}"[^>]*>([\\s\\S]*?)</row>`, "i");
  const rowMatch = sheetXml.match(rowRe);
  if (!rowMatch) return null;
  const ref = `${columnIndexToLetter(colIndex)}${rowNum}`;
  const cell = findCellInRowXml(rowMatch[1], ref);
  return cell?.style ?? null;
}

/**
 * Finds the last row number containing non-empty content in the target sheet XML.
 */
function findLastDataRow(sheetXml: string, headerRow: number, allowedCols?: Set<number>): number {
  const rowRe = /<row\b[^>]*\br="(\d+)"[^>]*>([\s\S]*?)<\/row>/gi;
  let lastData = headerRow;
  let m: RegExpExecArray | null;
  while ((m = rowRe.exec(sheetXml)) !== null) {
    const rNum = parseInt(m[1], 10);
    if (rNum <= headerRow) continue;
    const inner = m[2];
    const cellRe = /<c\b([^>]*)>([\s\S]*?)<\/c>/gi;
    let cm: RegExpExecArray | null;
    let hasValue = false;
    while ((cm = cellRe.exec(inner)) !== null) {
      const attrs = cm[1];
      const body = cm[2];
      const rMatch = attrs.match(/\br="([A-Z]+)\d+"/i);
      if (!rMatch) continue;
      const cIdx = colLettersToIndex(rMatch[1].toUpperCase());
      if (allowedCols && allowedCols.size > 0 && !allowedCols.has(cIdx)) continue;
      if (/<f\b/i.test(body)) continue; // Ignore formula-only template rows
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

/**
 * Inserts or updates a single cell inside a worksheet's <sheetData> XML while keeping
 * ascending row/cell order and preserving every attribute, border, style, width, and formula.
 */
function setCellInSheetXml(
  sheetXml: string,
  cellRef: string,
  value: string,
  preferredStyle: string | null,
  skipIfFormula = true
): { xml: string; written: boolean } {
  const { col, row } = parseCellRef(cellRef);
  const rowRe = new RegExp(`(<row\\b[^>]*\\br="${row}"[^>]*)(?:/>|>([\\s\\S]*?)</row>)`, "i");
  const rowMatch = rowRe.exec(sheetXml);

  if (rowMatch) {
    const isSelfClosing = rowMatch[0].endsWith("/>");
    const openAttrs = rowMatch[1];
    const inner = isSelfClosing ? "" : rowMatch[2] || "";

    const existing = findCellInRowXml(inner, cellRef);
    if (existing) {
      if (skipIfFormula && existing.isFormula) {
        return { xml: sheetXml, written: false };
      }
      const nextCell = buildCellXml(cellRef, value, existing.style ?? preferredStyle);
      const nextInner = inner.slice(0, existing.start) + nextCell + inner.slice(existing.end);
      const nextRow = `${openAttrs}>${nextInner}</row>`;
      return {
        xml: sheetXml.slice(0, rowMatch.index) + nextRow + sheetXml.slice(rowMatch.index + rowMatch[0].length),
        written: true,
      };
    }

    // Insert cell in ascending column order inside this existing row
    const newCell = buildCellXml(cellRef, value, preferredStyle);
    const cellScanRe = /<c\b[^>]*\br="([A-Z]+)\d+"[^>]*(?:\/>|>[\s\S]*?<\/c>)/gi;
    let insertAt = inner.length;
    let cm: RegExpExecArray | null;
    while ((cm = cellScanRe.exec(inner)) !== null) {
      const existingCol = colLettersToIndex(cm[1].toUpperCase());
      if (existingCol > col) {
        insertAt = cm.index;
        break;
      }
    }
    const nextInner = inner.slice(0, insertAt) + newCell + inner.slice(insertAt);
    const nextRow = `${openAttrs}>${nextInner}</row>`;
    return {
      xml: sheetXml.slice(0, rowMatch.index) + nextRow + sheetXml.slice(rowMatch.index + rowMatch[0].length),
      written: true,
    };
  }

  // Create a new <row r="row"> inserted in ascending row order inside <sheetData>
  const sheetDataRe = /(<sheetData\b[^>]*>)([\s\S]*?)(<\/sheetData>)/i;
  const selfClosingSd = /<sheetData\b[^>]*\/>/i;
  const newRowXml = `<row r="${row}">${buildCellXml(cellRef, value, preferredStyle)}</row>`;

  const sdMatch = sheetDataRe.exec(sheetXml);
  if (sdMatch) {
    const innerSd = sdMatch[2];
    const rowScanRe = /<row\b[^>]*\br="(\d+)"[^>]*(?:\/>|>[\s\S]*?<\/row>)/gi;
    let insertAt = innerSd.length;
    let rm: RegExpExecArray | null;
    while ((rm = rowScanRe.exec(innerSd)) !== null) {
      if (parseInt(rm[1], 10) > row) {
        insertAt = rm.index;
        break;
      }
    }
    const nextInnerSd = innerSd.slice(0, insertAt) + newRowXml + innerSd.slice(insertAt);
    return {
      xml:
        sheetXml.slice(0, sdMatch.index) +
        sdMatch[1] +
        nextInnerSd +
        sdMatch[3] +
        sheetXml.slice(sdMatch.index + sdMatch[0].length),
      written: true,
    };
  }

  const emptySdMatch = selfClosingSd.exec(sheetXml);
  if (emptySdMatch) {
    return {
      xml:
        sheetXml.slice(0, emptySdMatch.index) +
        `<sheetData>${newRowXml}</sheetData>` +
        sheetXml.slice(emptySdMatch.index + emptySdMatch[0].length),
      written: true,
    };
  }

  return { xml: sheetXml, written: false };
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
  if (/<calcPr\b[^>]*\bfullCalcOnLoad=/i.test(workbookXml)) {
    return workbookXml.replace(/fullCalcOnLoad="[^"]*"/i, 'fullCalcOnLoad="1"');
  }
  if (/<calcPr\b[^>]*\/?>/i.test(workbookXml)) {
    return workbookXml.replace(/<calcPr\b([^>]*?)(\/?)>/i, '<calcPr$1 fullCalcOnLoad="1"$2>');
  }
  return workbookXml.replace(/<\/workbook>/i, '<calcPr fullCalcOnLoad="1"/></workbook>');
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

function getPlainCellValue(cellXml: string, sharedStrings: string[]): string {
  const isShared = /\bt="s"/i.test(cellXml);
  if (isShared) {
    const vMatch = cellXml.match(/<v>(\d+)<\/v>/i);
    if (vMatch) return (sharedStrings[parseInt(vMatch[1], 10)] ?? "").trim();
  }
  const tMatch = cellXml.match(/<t[^>]*>([\s\S]*?)<\/t>/i);
  if (tMatch) {
    return decodeXmlEntities(tMatch[1]).trim();
  }
  const vMatch = cellXml.match(/<v>([\s\S]*?)<\/v>/i);
  return vMatch ? vMatch[1].trim() : "";
}

function readRowCellText(
  sheetXml: string,
  cellRef: string,
  sharedStrings: string[]
): { value: string; isFormula: boolean } {
  const { row } = parseCellRef(cellRef);
  const rowRe = new RegExp(`<row\\b[^>]*\\br="${row}"[^>]*>([\\s\\S]*?)</row>`, "i");
  const rowMatch = sheetXml.match(rowRe);
  if (!rowMatch) return { value: "", isFormula: false };
  const cell = findCellInRowXml(rowMatch[1], cellRef);
  if (!cell) return { value: "", isFormula: false };
  return {
    value: getPlainCellValue(cell.fullMatch, sharedStrings),
    isFormula: cell.isFormula,
  };
}

/**
 * Parses an inline "Label: Value" cell such as "CNIC: 35202-1234567-1" or "Title of Account:".
 * Ignores URLs (http:/https:), clock times (12:30), or overly long sentences.
 */
export function parseInlineLabelValueCell(
  rawText: string
): { label: string; separator: string; value: string } | null {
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

  let best: { fieldKey: string; confidence: number; reason: string } | null = null;

  for (const field of template.fields) {
    const res = explainFieldToLabel(
      field.key,
      field.label,
      field.anchors,
      cleanLabel,
      customSynonyms,
      "balanced"
    );
    let score = applyAntiSwapPenalty(cleanLabel, field.key, res.score);

    if (score > (best?.confidence ?? 0)) {
      best = { fieldKey: field.key, confidence: score, reason: res.reason };
    }
  }

  return best && best.confidence >= 76 ? best : null;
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
  const rowRe = /<row\b[^>]*\br="(\d+)"[^>]*>([\s\S]*?)<\/row>/gi;
  let m: RegExpExecArray | null;
  while ((m = rowRe.exec(sheetXml)) !== null) {
    const rNum = parseInt(m[1], 10);
    if (rNum <= headerRow) continue;
    const cell = findCellInRowXml(m[2], `${colLetter}${rNum}`);
    if (!cell || cell.isFormula) continue;
    const val = getPlainCellValue(cell.fullMatch, sharedStrings).toLowerCase();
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
export async function detectPrimaryFormulaSourceRow(
  sourceBuffer: ArrayBuffer,
  profile: WorkbookProfile
): Promise<number | null> {
  const masterName = profile.masterSheetName;
  if (!masterName) return null;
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
      if (!xml) continue;
      const formulaRe = /<f\b[^>]*>([\s\S]*?)<\/f>/gi;
      let fm: RegExpExecArray | null;
      while ((fm = formulaRe.exec(xml)) !== null) {
        const expr = fm[1];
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
  return bestCount >= 2 ? bestRow : null;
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
  } = opts;

  const isRemittanceLabel = (lbl: string, fk?: string) =>
    /(e[\s-]*remit|remittance|remitter|home[\s-]*remit)/i.test(lbl) ||
    Boolean(fk && /(remit|remittance|remitter)/i.test(fk));

  const isColumnAllowedForActivePacket = (col: AnalyzedSheetInfo["columns"][number]): boolean => {
    if (packetType && packetType !== "remittance" && isRemittanceLabel(col.header, col.mappedFieldKey)) {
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

  const mappedCols = masterSheet.columns.filter((c) => {
    if (!c.mappedFieldKey || c.isFormulaColumn) return false;
    if (!isColumnAllowedForActivePacket(c)) return false;
    if (selectedFieldKeys && !selectedFieldKeys.has(c.mappedFieldKey)) return false;
    return true;
  });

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
    extractedValues: Record<string, string>
  ): string {
    const norm = header.replace(/[\s\u00A0]+/g, " ").trim().toLowerCase();
    // Final hard anti-swap safety gate before writing ANY value to Excel
    if (applyAntiSwapPenalty(header, fieldKey, 100) < 60) {
      return "";
    }
    const isAccountTitle = /\b(title\s+of\s+(the\s+)?account|account\s+title|a\/?c\s+title|act\s+title)\b|^title$/.test(norm);
    if (isAccountTitle && extractedValues.title_of_account?.trim()) {
      return extractedValues.title_of_account.trim();
    }
    const isIndividualName =
      (/\b(customer\s+name|applicant\s+name|account\s+holder\s+name|holder\s+name|name\s+as\s+per\s+cnic|full\s+name)\b/.test(norm) ||
        /^name\s*[:\-]?$/i.test(norm)) &&
      !/(father|husband|mother|kin|nominee|branch|bank|employer|company|business|firm|shop|provider|title|officer|manager)/.test(norm);
    if (isIndividualName && extractedValues.name_as_per_cnic?.trim()) {
      return extractedValues.name_as_per_cnic.trim();
    }
    const val = (extractedValues[fieldKey] ?? "").trim();
    // Never write Operating Instructions / Marital Status words into a Designation cell
    if (
      fieldKey === "designation" &&
      /^(single|joint|either\s*or\s*survivor|eos|married|divorced|widowed|current\s*account|saving\s*account|yes|no|male|female|muslim)$/i.test(val)
    ) {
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

    for (let i = 0; i < masterSheet.columns.length; i++) {
      const col = masterSheet.columns[i];
      // Protect EVERY label cell and reserve its adjacent value cell so Step 2b never treats a value as a label!
      if (col.labelCellAddress) {
        verticalProtectedRefs.add(col.labelCellAddress.toUpperCase());
        writtenCellRefs.add(col.labelCellAddress.toUpperCase());
      }
      if (col.valueCellAddress) {
        verticalProtectedRefs.add(col.valueCellAddress.toUpperCase());
        if (col.rowNumber && typeof col.valueColIndex === "number") {
          reserveValueCell(col.rowNumber, col.valueColIndex);
        }
      }

      if (!col.mappedFieldKey || col.isFormulaColumn || !col.valueCellAddress) continue;
      if (!isColumnAllowedForActivePacket(col)) continue;
      if (selectedFieldKeys && !selectedFieldKeys.has(col.mappedFieldKey)) continue;

      const incomingVal = resolveIncomingValueForHeader(
        col.header,
        col.mappedFieldKey,
        extractedValues
      );
      onProgress?.({
        percent: 25 + Math.round(((i + 1) / totalPairs) * 35),
        detail: `Writing "${col.header}" → ${col.valueCellAddress} (${i + 1}/${totalPairs})`,
        current: i + 1,
        total: totalPairs,
      });
      if (incomingVal === "") continue;

      const cellRef = col.valueCellAddress.toUpperCase();
      const prev = readRowCellText(masterXml, cellRef, sharedStrings);
      if (prev.isFormula) {
        skippedCells.push({
          sheetName: masterSheet.name,
          cellRef,
          layoutKind: "row-label-value-pair",
          matchedLabel: col.header,
          fieldKey: col.mappedFieldKey,
          previousValue: prev.value,
          newValue: incomingVal,
          matchConfidence: col.confidence || 100,
          matchReason: `Vertical KV label "${col.header}"`,
          skippedReason: "Protected formula cell",
        });
        continue;
      }

      const res = setCellInSheetXml(masterXml, cellRef, incomingVal, null, true);
      if (res.written) {
        masterXml = res.xml;
        updatedCells += 1;
        pairSlotsUpdated += 1;
        writtenCellRefs.add(cellRef);
        const parsedRef = parseCellRef(cellRef);
        if (parsedRef.col > maxColWritten) maxColWritten = parsedRef.col;
        if (parsedRef.row > maxRowWritten) maxRowWritten = parsedRef.row;
        writtenChanges.push({
          sheetName: masterSheet.name,
          cellRef,
          layoutKind: "row-label-value-pair",
          matchedLabel: col.header,
          fieldKey: col.mappedFieldKey,
          previousValue: prev.value,
          newValue: incomingVal,
          matchConfidence: col.confidence || 90,
          matchReason: `Vertical Data sheet "${col.header}" → ${cellRef}`,
        });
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
      targetRow = lastData + 1;
      resolvedMode = "append";
    }

    const styleSourceRow = Math.max(profile.headerRow + 1, targetRow - 1);
    maxRowWritten = targetRow;
    const totalCols = Math.max(1, mappedCols.length);

    for (let i = 0; i < mappedCols.length; i++) {
      const col = mappedCols[i];
      const incomingVal = resolveIncomingValueForHeader(
        col.header,
        col.mappedFieldKey,
        extractedValues
      );
      onProgress?.({
        percent: 25 + Math.round(((i + 1) / totalCols) * 30),
        detail: `Writing "${col.header}" (${i + 1}/${totalCols})`,
        current: i + 1,
        total: totalCols,
      });
      if (incomingVal === "") continue;

      const cellRef = `${col.letter}${targetRow}`;
      const prev = readRowCellText(masterXml, cellRef, sharedStrings);
      if (prev.isFormula) {
        skippedCells.push({
          sheetName: masterSheet.name,
          cellRef,
          layoutKind: "table-column",
          matchedLabel: col.header,
          fieldKey: col.mappedFieldKey,
          previousValue: prev.value,
          newValue: incomingVal,
          matchConfidence: col.confidence || 100,
          matchReason: "Column mapping",
          skippedReason: "Protected formula cell",
        });
        continue;
      }

      const inheritedStyle =
        resolvedMode === "append"
          ? getStyleFromRow(masterXml, styleSourceRow, col.index)
          : null;

      const res = setCellInSheetXml(masterXml, cellRef, incomingVal, inheritedStyle, true);
      if (res.written) {
        masterXml = res.xml;
        updatedCells += 1;
        writtenCellRefs.add(cellRef);
        writtenChanges.push({
          sheetName: masterSheet.name,
          cellRef,
          layoutKind: "table-column",
          matchedLabel: col.header,
          fieldKey: col.mappedFieldKey,
          previousValue: prev.value,
          newValue: incomingVal,
          matchConfidence: col.confidence || 90,
          matchReason: `Table column "${col.header}"`,
        });
        if (col.index > maxColWritten) maxColWritten = col.index;
      }
    }
  }

  // 2) Intelligent inline "Label: Value" cells & multiple horizontal "Label | Value" pairs per row inside Data sheet
  if (enableLabelValueCells && template) {
    onProgress?.({ percent: 58, detail: `Checking "${masterSheet.name}" for Label:Value cells...` });
    const rowRe = /<row\b[^>]*\br="(\d+)"[^>]*>([\s\S]*?)<\/row>/gi;
    interface ScannedCell {
      row: number;
      col: number;
      ref: string;
      text: string;
      isFormula: boolean;
    }
    const rowCellsMap = new Map<number, ScannedCell[]>();
    let rm: RegExpExecArray | null;
    while ((rm = rowRe.exec(masterXml)) !== null) {
      const rNum = parseInt(rm[1], 10);
      if (rNum > 1000) continue; // Dynamic high bound for large Data sheets without choking on empty formatting rows
      const inner = rm[2];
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

    const pendingWrites: {
      cellRef: string;
      col: number;
      row: number;
      nextCellText: string;
      audit: CellWriteAudit;
    }[] = [];

    // 2a) Inline "Label: Value" cells anywhere in the Data sheet (including multiple per row!)
    for (const [rNum, cells] of rowCellsMap.entries()) {
      const byCol = new Map(cells.map((c) => [c.col, c]));
      for (const sc of cells) {
        if (sc.isFormula || !sc.text) continue;
        if (writtenCellRefs.has(sc.ref)) continue;

        const inline = parseInlineLabelValueCell(sc.text);
        if (!inline) continue;

        // If cell ends with a bare colon ("Father Name:") and the adjacent cell is a value cell
        // (not another label/inline cell), let step 2b fill the adjacent cell cleanly instead of mutating the label!
        if (inline.value === "") {
          const adj = byCol.get(sc.col + 1);
          const adjIsAnotherLabel =
            adj?.text &&
            (Boolean(parseInlineLabelValueCell(adj.text)) || /[:：=]\s*$/.test(adj.text.trim()));
          if (!adjIsAnotherLabel) continue;
        }

        const hit = matchLabelToFieldSafe(inline.label, template, customSynonyms);
        if (!hit) continue;
        if (packetType && packetType !== "remittance" && isRemittanceLabel(inline.label, hit.fieldKey)) continue;
        if (selectedFieldKeys && !selectedFieldKeys.has(hit.fieldKey)) continue;

        const incomingVal = (extractedValues[hit.fieldKey] ?? "").trim();
        if (!incomingVal) continue;

        // Preserve exact label prefix + colon spacing from the user's cell
        const sepTrimmed = inline.separator.trimEnd();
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

    // 2b) Multiple horizontal "Label | Value" pairs on the same row (e.g. A2=Name | B2=Val | C2=CNIC | D2=Val)
    // Skip entirely for Vertical KV sheets (all label/value addresses are already mapped cleanly in Step 1).
    if (!isVerticalKv) for (const [rNum, cells] of rowCellsMap.entries()) {
      if (mappedCols.length >= 3 && rNum === profile.headerRow) continue;
      // Avoid overwriting historical rows in a multi-row table unless explicitly targeted or row has <= 1 table hit
      if (mappedCols.length >= 4 && rNum > profile.headerRow && rNum !== targetRow && resolvedMode === "append") {
        // Still allow if the row clearly looks like a label-value form strip (at least 2 cells ending in ":")
        const colonCount = cells.filter((c) => /[:：]\s*$/.test(c.text.trim()) && !parseInlineLabelValueCell(c.text)?.value).length;
        if (colonCount < 2) continue;
      }

      const byCol = new Map(cells.map((c) => [c.col, c]));
      for (const sc of cells) {
        if (sc.isFormula || !sc.text) continue;
        if (writtenCellRefs.has(sc.ref) || verticalProtectedRefs.has(sc.ref)) continue;
        if (reservedValueCellsByRow.get(rNum)?.has(sc.col)) continue;

        const trimmed = sc.text.trim();
        // If it already contains "Label: Value" with a non-empty value, handled in 2a
        const maybeInline = parseInlineLabelValueCell(trimmed);
        const endsWithColon = /[:：=]\s*$/.test(trimmed);
        if (maybeInline && maybeInline.value !== "") continue;

        // Require either a trailing colon OR strong label match + non-header row context
        // (allow row 1 on pure key-value sheets that have zero mapped table columns)
        if (!endsWithColon && !isVerticalKv && mappedCols.length > 0 && rNum === profile.headerRow) continue;

        const labelText = endsWithColon ? trimmed.replace(/[:：=]\s*$/, "").trim() : trimmed;
        const hit = matchLabelToFieldSafe(labelText, template, customSynonyms);
        if (!hit || hit.confidence < (endsWithColon ? 76 : 86)) continue;
        if (selectedFieldKeys && !selectedFieldKeys.has(hit.fieldKey)) continue;

        const incomingVal = resolveIncomingValueForHeader(labelText, hit.fieldKey, extractedValues);
        if (!incomingVal) continue;

        const targetCol = sc.col + 1;
        const targetRef = `${columnIndexToLetter(targetCol)}${rNum}`;
        if (writtenCellRefs.has(targetRef) || verticalProtectedRefs.has(targetRef)) continue;
        // Reserve targetCol on this row so the value cell right next to this label is NEVER re-scanned as a label!
        reserveValueCell(rNum, targetCol);

        const adj = byCol.get(targetCol);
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

        // Guard: don't overwrite an adjacent cell that is clearly another field's label
        if (adj?.text) {
          const adjHit = matchLabelToFieldSafe(adj.text, template, customSynonyms);
          if (adjHit && adjHit.confidence >= 88 && adjHit.fieldKey !== hit.fieldKey) {
            continue;
          }
          // Skip if it's already an inline "Label: Value" cell of its own
          if (parseInlineLabelValueCell(adj.text)) continue;
        }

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

    for (const pw of pendingWrites) {
      if (writtenCellRefs.has(pw.cellRef)) continue;
      const res = setCellInSheetXml(masterXml, pw.cellRef, pw.nextCellText, null, true);
      if (res.written) {
        masterXml = res.xml;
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
        return Boolean((extractedValues[sl.suggestedFieldKey] ?? "").trim());
      });
      if (enabledSlots.length === 0) continue;

      let formXml = await zip.file(sheet.xmlPath)?.async("string");
      if (!formXml) continue;

      let sheetChanged = false;
      for (const slot of enabledSlots) {
        const val = (extractedValues[slot.suggestedFieldKey] ?? "").trim();
        const res = setCellInSheetXml(formXml, slot.cellAddress, val, null, true);
        if (res.written) {
          formXml = res.xml;
          formCellsUpdated += 1;
          sheetChanged = true;
          writtenChanges.push({
            sheetName: sheet.name,
            cellRef: slot.cellAddress,
            layoutKind: "form-slot",
            matchedLabel: slot.labelText,
            fieldKey: slot.suggestedFieldKey,
            previousValue: slot.currentValue,
            newValue: val,
            matchConfidence: slot.confidence,
            matchReason: `Direct form slot "${slot.labelText}"`,
          });
        }
      }

      if (sheetChanged) {
        zip.file(sheet.xmlPath, formXml);
        touchedPaths.add(sheet.xmlPath);
      }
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
    { type: "arraybuffer", compression: "DEFLATE" },
    (meta) => {
      onProgress?.({
        percent: 74 + Math.round((meta.percent / 100) * 24),
        detail: `Packaging ${profile.fileName}...`,
      });
    }
  );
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
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
