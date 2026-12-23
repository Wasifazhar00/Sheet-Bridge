import * as XLSX from "xlsx";
import type {
  AnalyzedSheetInfo,
  ApplicantRole,
  DependentClassification,
  FormPrintConfig,
  JointAccountMode,
  WorkbookBorderEdge,
  WorkbookCellStyle,
  WorkbookEmbeddedImage,
  WorkbookProfile,
  WorkbookSheetPrintSetup,
  WorkbookSheetVisuals,
} from "../types";
import { columnIndexToLetter } from "./excelEngine";
import { FIELD_ALIASES } from "./offlineAi";
import { hasUrdu, normalizeForMatching } from "./urduText";

export interface PrintableApplicantRecord {
  id: string;
  label: string;
  sourceFile: string;
  role: ApplicantRole;
  values: Record<string, string>;
  accountTitle?: string;
  customerName?: string;
  incomeStatus?: DependentClassification;
  jointAccountMode?: JointAccountMode;
  fundsProviderName?: string;
  fundsProviderSource?: string;
}

export interface RenderedSheetCell {
  row: number;
  col: number;
  colSpan: number;
  rowSpan: number;
  text: string;
  isHeader: boolean;
  isLabel: boolean;
  isFormulaResult: boolean;
  align: "left" | "center" | "right";
  isRtl: boolean;
  isBold: boolean;
  isTitleRow: boolean;
  /** Genuine OpenXML cell styling from the original .xlsx workbook */
  style?: WorkbookCellStyle;
  /** Identifier for one-click per-form, per-field Keep/Skip control */
  fieldId?: string;
  fieldLabel?: string;
  isExcluded?: boolean;
}

export interface SheetInspectableField {
  id: string;
  label: string;
  cellAddress: string;
  value: string;
  hasFormula: boolean;
  isBlank: boolean;
}

export interface RenderedFormPage {
  id: string;
  pageNumber: number;
  sheetName: string;
  sheetRole: AnalyzedSheetInfo["role"];
  recordId: string;
  recordLabel: string;
  applicantRole: string;
  sourceFile: string;
  colWidths: number[];
  colWidthsChars?: Record<number, number>;
  rowHeightsPt?: Record<number, number>;
  images?: WorkbookEmbeddedImage[];
  maxCol: number;
  startCol?: number;
  printSetup?: WorkbookSheetPrintSetup;
  rows: RenderedSheetCell[][];
}

// ---------- Safe offline cell ref & formula evaluation helpers ----------

function colLettersToIndex(letters: string): number {
  let idx = 0;
  for (let i = 0; i < letters.length; i++) {
    idx = idx * 26 + (letters.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function unquoteSheetName(name: string): string {
  const s = name.trim();
  if (s.startsWith("'") && s.endsWith("'")) {
    return s.slice(1, -1).replace(/''/g, "'");
  }
  return s;
}

function parseFullRef(rawRef: string, defaultSheet: string): { sheet: string; col: number; row: number } | null {
  let sheet = defaultSheet;
  let cellPart = rawRef.trim();
  const bang = cellPart.lastIndexOf("!");
  if (bang >= 0) {
    sheet = unquoteSheetName(cellPart.slice(0, bang));
    cellPart = cellPart.slice(bang + 1);
  }
  const m = cellPart.replace(/\$/g, "").match(/^([A-Z]+)(\d+)$/i);
  if (!m) return null;
  return {
    sheet,
    col: colLettersToIndex(m[1].toUpperCase()),
    row: parseInt(m[2], 10) - 1,
  };
}

function splitTopLevelArgs(argStr: string): string[] {
  const parts: string[] = [];
  let depth = 0;
  let inQuote = false;
  let cur = "";
  for (let i = 0; i < argStr.length; i++) {
    const ch = argStr[i];
    if (ch === '"') inQuote = !inQuote;
    if (!inQuote) {
      if (ch === "(") depth += 1;
      else if (ch === ")") depth -= 1;
      else if (ch === "," && depth === 0) {
        parts.push(cur.trim());
        cur = "";
        continue;
      }
    }
    cur += ch;
  }
  if (cur.trim() !== "") parts.push(cur.trim());
  return parts;
}

function splitTopLevelConcat(expr: string): string[] {
  const parts: string[] = [];
  let depth = 0;
  let inQuote = false;
  let cur = "";
  for (let i = 0; i < expr.length; i++) {
    const ch = expr[i];
    if (ch === '"') inQuote = !inQuote;
    if (!inQuote) {
      if (ch === "(") depth += 1;
      else if (ch === ")") depth -= 1;
      else if (ch === "&" && depth === 0) {
        parts.push(cur.trim());
        cur = "";
        continue;
      }
    }
    cur += ch;
  }
  if (cur.trim() !== "") parts.push(cur.trim());
  return parts;
}

function resolveValueForLabelOrKey(
  record: PrintableApplicantRecord,
  labelOrHeader: string,
  fieldKey: string
): string {
  const normLabel = normalizeForMatching(labelOrHeader || "").toLowerCase();
  const isAccountTitleSlot =
    /\b(title\s+of\s+(the\s+)?account|account\s+title|a\/c\s+title|ac\s+title|عنوان\s*کھاتہ|اکاؤنٹ\s*ٹائٹل)\b/.test(
      normLabel
    ) || /(title_of_account|account_title)/.test(fieldKey.toLowerCase());

  if (isAccountTitleSlot) {
    return (record.accountTitle || record.values.title_of_account || record.values[fieldKey] || "").trim();
  }

  const isIndividualNameSlot =
    (fieldKey === "name_as_per_cnic" ||
      /(customer_name|applicant_name|holder_name)/.test(fieldKey.toLowerCase()) ||
      /\b(customer\s+name|applicant\s+name|account\s+holder\s+name|holder\s+name|name\s+as\s+per\s+cnic|full\s+name)\b/.test(
        normLabel
      ) ||
      /^name\s*[:\-]?$/i.test(normLabel)) &&
    !/(father|husband|mother|kin|nominee|branch|bank|employer|company|title|officer|manager)/.test(
      normLabel
    );

  if (isIndividualNameSlot && record.customerName) {
    return record.customerName.trim();
  }

  return (record.values[fieldKey] ?? "").trim();
}

function buildInjectedMasterValues(
  masterSheetInfo: AnalyzedSheetInfo | undefined,
  record: PrintableApplicantRecord | null
): Map<number, string> {
  const map = new Map<number, string>();
  if (!masterSheetInfo || !record) return map;
  for (const col of masterSheetInfo.columns) {
    if (!col.mappedFieldKey || col.isFormulaColumn) continue;
    const val = resolveValueForLabelOrKey(record, col.header, col.mappedFieldKey);
    if (val) map.set(col.index, val);
  }
  return map;
}

function detectSlotApplicantRole(labelText: string, defaultRole: ApplicantRole): ApplicantRole {
  const n = normalizeForMatching(labelText).toLowerCase();
  if (/(joint\s*3|3rd|third|applicant\s*3)/.test(n)) return "Joint Applicant 3";
  if (/(joint|2nd|second|co[\s-]?applicant|applicant\s*2)/.test(n)) return "Joint Applicant 2";
  if (/(authorized\s+signatory|signatory)/.test(n)) return "Authorized Signatory";
  return defaultRole;
}

const NON_FILLABLE_FORM_LABEL_RE =
  /\b(signature|sign\b|signed|thumb|impression|stamp|seal|witness|attestation|acknowledg|verified|checked|approved|terms|conditions|declaration|date\s+of\s+sign|for\s+office|for\s+branch|for\s+bank|remarks|notes|manager|officer\s+sign|initial)\b/i;
const NON_FILLABLE_URDU_LABEL_RE = /(دستخط|انگوٹھا|مہر|گواہ|شرائط|ضوابط|اقرار)/;

function matchFieldKeyForPlainLabel(labelText: string): string | null {
  const raw = labelText.replace(/[\s\u00A0]+/g, " ").trim();
  if (!raw || NON_FILLABLE_FORM_LABEL_RE.test(raw) || NON_FILLABLE_URDU_LABEL_RE.test(raw)) {
    return null;
  }
  const norm = normalizeForMatching(raw)
    .toLowerCase()
    .replace(/[:?()]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!norm || norm.length < 2) return null;

  let bestKey: string | null = null;
  let bestScore = 0;

  for (const [fieldKey, aliases] of Object.entries(FIELD_ALIASES)) {
    const candidates = [fieldKey.replace(/_/g, " "), ...aliases];
    for (const c of candidates) {
      const nc = normalizeForMatching(c).toLowerCase().trim();
      if (!nc) continue;
      let score = 0;
      if (norm === nc) score = 100;
      else if (norm.includes(nc) && nc.length >= 4 && norm.length <= nc.length + 14) {
        score = Math.round(78 + (nc.length / norm.length) * 18);
      } else if (nc.includes(norm) && norm.length >= 4 && nc.length <= norm.length + 12) {
        score = Math.round(72 + (norm.length / nc.length) * 16);
      }
      if (score > bestScore) {
        bestScore = score;
        bestKey = fieldKey;
      }
    }
  }

  return bestScore >= 86 ? bestKey : null;
}

function createFormulaEvaluator(
  wb: XLSX.WorkBook,
  masterSheetName: string,
  headerRowCount: number,
  injectedRowIndex: number | null,
  injectedCols: Map<number, string>,
  isolateToSingleRecord: boolean
) {
  const sheetCache = new Map<string, XLSX.WorkSheet>();
  for (const name of wb.SheetNames) {
    sheetCache.set(name, wb.Sheets[name]);
    sheetCache.set(name.toLowerCase(), wb.Sheets[name]);
  }

  const getWs = (name: string): XLSX.WorkSheet | undefined =>
    sheetCache.get(name) || sheetCache.get(name.toLowerCase());

  const getRangeDim = (ws: XLSX.WorkSheet): { maxRow: number; maxCol: number } => {
    const ref = ws["!ref"];
    if (!ref) return { maxRow: 0, maxCol: 0 };
    const decoded = XLSX.utils.decode_range(ref);
    return { maxRow: decoded.e.r, maxCol: decoded.e.c };
  };

  const getRawCell = (sheetName: string, row: number, col: number, depth: number): string => {
    if (depth > 8) return "";

    const isMaster = sheetName.toLowerCase() === masterSheetName.toLowerCase();
    // When previewing a selected record, isolate ALL Master Sheet data rows to that single record
    // so formulas referencing row 2 (=Data!B2) and formulas referencing the last row never mix two customers!
    if (isMaster && injectedRowIndex !== null && row >= headerRowCount) {
      if (isolateToSingleRecord || row === injectedRowIndex) {
        return injectedCols.get(col) ?? "";
      }
    }

    const ws = getWs(sheetName);
    if (!ws) return "";
    const addr = XLSX.utils.encode_cell({ r: row, c: col });
    const cell = ws[addr] as XLSX.CellObject | undefined;
    if (!cell) return "";
    if (cell.f) {
      const evaluated = evalExpr(cell.f, sheetName, depth + 1);
      if (evaluated !== "") return evaluated;
    }
    if (cell.w !== undefined && cell.w !== null) return String(cell.w);
    if (cell.v !== undefined && cell.v !== null) return String(cell.v);
    return "";
  };

  const countNonEmptyInRange = (rawRange: string, currentSheet: string, depth: number): number => {
    let sheet = currentSheet;
    let rangePart = rawRange.trim();
    const bang = rangePart.lastIndexOf("!");
    if (bang >= 0) {
      sheet = unquoteSheetName(rangePart.slice(0, bang));
      rangePart = rangePart.slice(bang + 1);
    }
    const clean = rangePart.replace(/\$/g, "");
    const ws = getWs(sheet);
    if (!ws) return 0;
    const dim = getRangeDim(ws);

    const isMasterRange = sheet.toLowerCase() === masterSheetName.toLowerCase();
    // Whole-column range like A:A
    const colOnly = clean.match(/^([A-Z]+):([A-Z]+)$/i);
    if (colOnly) {
      if (isMasterRange && isolateToSingleRecord && injectedRowIndex !== null) {
        return headerRowCount + 1;
      }
      const c1 = colLettersToIndex(colOnly[1].toUpperCase());
      const c2 = colLettersToIndex(colOnly[2].toUpperCase());
      let count = 0;
      const limitRow = Math.max(dim.maxRow, injectedRowIndex ?? 0);
      for (let r = 0; r <= Math.min(limitRow, 500); r++) {
        for (let c = c1; c <= c2; c++) {
          if (getRawCell(sheet, r, c, depth + 1).trim() !== "") count += 1;
        }
      }
      return count;
    }

    // Standard range like A1:C20
    const std = clean.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
    if (std) {
      const c1 = colLettersToIndex(std[1].toUpperCase());
      const r1 = parseInt(std[2], 10) - 1;
      const c2 = colLettersToIndex(std[3].toUpperCase());
      const r2 = parseInt(std[4], 10) - 1;
      let count = 0;
      for (let r = r1; r <= Math.min(r2, 500); r++) {
        for (let c = c1; c <= c2; c++) {
          if (getRawCell(sheet, r, c, depth + 1).trim() !== "") count += 1;
        }
      }
      return count;
    }

    const single = parseFullRef(rawRange, currentSheet);
    if (single && getRawCell(single.sheet, single.row, single.col, depth + 1).trim() !== "") {
      return 1;
    }
    return 0;
  };

  const sumRange = (rawRange: string, currentSheet: string, depth: number): number => {
    let sheet = currentSheet;
    let rangePart = rawRange.trim();
    const bang = rangePart.lastIndexOf("!");
    if (bang >= 0) {
      sheet = unquoteSheetName(rangePart.slice(0, bang));
      rangePart = rangePart.slice(bang + 1);
    }
    const clean = rangePart.replace(/\$/g, "");
    const std = clean.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
    if (!std) return 0;
    const c1 = colLettersToIndex(std[1].toUpperCase());
    const r1 = parseInt(std[2], 10) - 1;
    const c2 = colLettersToIndex(std[3].toUpperCase());
    const r2 = parseInt(std[4], 10) - 1;
    let total = 0;
    for (let r = r1; r <= Math.min(r2, 500); r++) {
      for (let c = c1; c <= c2; c++) {
        const num = Number(getRawCell(sheet, r, c, depth + 1).replace(/,/g, ""));
        if (Number.isFinite(num)) total += num;
      }
    }
    return total;
  };

  const evalExpr = (raw: string, currentSheet: string, depth: number): string => {
    if (depth > 8) return "";
    const expr = raw.trim().replace(/^=/, "");
    if (!expr) return "";

    // String literal
    if (expr.startsWith('"') && expr.endsWith('"') && !expr.slice(1, -1).includes('"')) {
      return expr.slice(1, -1);
    }

    // Numeric literal
    if (/^-?\d+(?:\.\d+)?$/.test(expr)) {
      return expr;
    }

    // Concatenation operator &
    const concatParts = splitTopLevelConcat(expr);
    if (concatParts.length > 1) {
      return concatParts.map((p) => evalExpr(p, currentSheet, depth + 1)).join("");
    }

    // Function calls
    const fnMatch = expr.match(/^([A-Z0-9_]+)\(([\s\S]*)\)$/i);
    if (fnMatch) {
      const fn = fnMatch[1].toUpperCase();
      const args = splitTopLevelArgs(fnMatch[2]);

      if (fn === "COUNTA") {
        return String(args.reduce((acc, a) => acc + countNonEmptyInRange(a, currentSheet, depth + 1), 0));
      }
      if (fn === "COUNT") {
        return String(args.reduce((acc, a) => acc + countNonEmptyInRange(a, currentSheet, depth + 1), 0));
      }
      if (fn === "SUM") {
        const sum = args.reduce((acc, a) => acc + sumRange(a, currentSheet, depth + 1), 0);
        return Number.isInteger(sum) ? String(sum) : sum.toFixed(2);
      }
      if (fn === "UPPER" && args[0]) {
        return evalExpr(args[0], currentSheet, depth + 1).toUpperCase();
      }
      if (fn === "LOWER" && args[0]) {
        return evalExpr(args[0], currentSheet, depth + 1).toLowerCase();
      }
      if (fn === "TRIM" && args[0]) {
        return evalExpr(args[0], currentSheet, depth + 1).replace(/\s+/g, " ").trim();
      }
      if (fn === "CONCAT" || fn === "CONCATENATE") {
        return args.map((a) => evalExpr(a, currentSheet, depth + 1)).join("");
      }
      if (fn === "LEFT" && args[0]) {
        const txt = evalExpr(args[0], currentSheet, depth + 1);
        const parsedLen = args[1] ? parseInt(evalExpr(args[1], currentSheet, depth + 1), 10) : 1;
        const len = Number.isFinite(parsedLen) ? Math.max(0, parsedLen) : 1;
        return len === 0 ? "" : txt.slice(0, len);
      }
      if (fn === "RIGHT" && args[0]) {
        const txt = evalExpr(args[0], currentSheet, depth + 1);
        const parsedLen = args[1] ? parseInt(evalExpr(args[1], currentSheet, depth + 1), 10) : 1;
        const len = Number.isFinite(parsedLen) ? Math.max(0, parsedLen) : 1;
        return len === 0 ? "" : txt.slice(Math.max(0, txt.length - len));
      }
      if (fn === "IF" && args.length >= 2) {
        const cond = args[0];
        const eq = cond.match(/^(.+?)(>=|<=|<>|!=|=|>|<)(.+)$/);
        let truth = false;
        if (eq) {
          const left = evalExpr(eq[1], currentSheet, depth + 1);
          const op = eq[2];
          const right = evalExpr(eq[3], currentSheet, depth + 1);
          const lNum = Number(left.replace(/,/g, ""));
          const rNum = Number(right.replace(/,/g, ""));
          const bothNum = left.trim() !== "" && right.trim() !== "" && Number.isFinite(lNum) && Number.isFinite(rNum);
          if (op === "=") truth = left === right;
          else if (op === "<>" || op === "!=") truth = left !== right;
          else if (op === ">=") truth = bothNum ? lNum >= rNum : left >= right;
          else if (op === "<=") truth = bothNum ? lNum <= rNum : left <= right;
          else if (op === ">") truth = bothNum ? lNum > rNum : left > right;
          else if (op === "<") truth = bothNum ? lNum < rNum : left < right;
        } else {
          const val = evalExpr(cond, currentSheet, depth + 1);
          truth = Boolean(val && val !== "0" && val.toUpperCase() !== "FALSE");
        }
        return evalExpr(truth ? args[1] : args[2] || '""', currentSheet, depth + 1);
      }
      if (fn === "INDEX" && args.length >= 2) {
        let rangeRaw = args[0].trim();
        let targetSheet = currentSheet;
        const bang = rangeRaw.lastIndexOf("!");
        if (bang >= 0) {
          targetSheet = unquoteSheetName(rangeRaw.slice(0, bang));
          rangeRaw = rangeRaw.slice(bang + 1);
        }
        const rowNum = parseInt(evalExpr(args[1], currentSheet, depth + 1), 10);
        const colNum = args[2] ? parseInt(evalExpr(args[2], currentSheet, depth + 1), 10) : 1;
        if (!Number.isFinite(rowNum) || rowNum <= 0) return "";
        const cleanRange = rangeRaw.replace(/\$/g, "");
        const colOnly = cleanRange.match(/^([A-Z]+):([A-Z]+)$/i);
        if (colOnly) {
          const c = colLettersToIndex(colOnly[1].toUpperCase()) + Math.max(0, colNum - 1);
          return getRawCell(targetSheet, rowNum - 1, c, depth + 1);
        }
        const std = cleanRange.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
        if (std) {
          const c = colLettersToIndex(std[1].toUpperCase()) + Math.max(0, colNum - 1);
          const r = parseInt(std[2], 10) - 1 + (rowNum - 1);
          return getRawCell(targetSheet, r, c, depth + 1);
        }
      }
      if (fn === "MID" && args.length >= 3) {
        const txt = evalExpr(args[0], currentSheet, depth + 1);
        const start = Math.max(1, parseInt(evalExpr(args[1], currentSheet, depth + 1), 10) || 1);
        const count = Math.max(0, parseInt(evalExpr(args[2], currentSheet, depth + 1), 10) || 0);
        return txt.slice(start - 1, start - 1 + count);
      }
      if (fn === "VLOOKUP" && args.length >= 3) {
        const needle = evalExpr(args[0], currentSheet, depth + 1).trim().toLowerCase();
        let rangeRaw = args[1].trim();
        let targetSheet = currentSheet;
        const bang = rangeRaw.lastIndexOf("!");
        if (bang >= 0) {
          targetSheet = unquoteSheetName(rangeRaw.slice(0, bang));
          rangeRaw = rangeRaw.slice(bang + 1);
        }
        const colIdxOffset = Math.max(1, parseInt(evalExpr(args[2], currentSheet, depth + 1), 10) || 1) - 1;
        const cleanRange = rangeRaw.replace(/\$/g, "");
        const colOnly = cleanRange.match(/^([A-Z]+):([A-Z]+)$/i);
        const std = cleanRange.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
        const wsTarget = getWs(targetSheet);
        if (wsTarget && (colOnly || std)) {
          const cStart = colLettersToIndex((colOnly ? colOnly[1] : std![1]).toUpperCase());
          const rStart = std ? parseInt(std[2], 10) - 1 : 0;
          const rEnd = std ? Math.min(parseInt(std[4], 10) - 1, 500) : Math.min(getRangeDim(wsTarget).maxRow, 500);
          const isMasterTarget = targetSheet.toLowerCase() === masterSheetName.toLowerCase();
          if (isMasterTarget && isolateToSingleRecord && injectedRowIndex !== null) {
            return getRawCell(targetSheet, headerRowCount, cStart + colIdxOffset, depth + 1);
          }
          for (let r = rStart; r <= rEnd; r++) {
            const candidate = getRawCell(targetSheet, r, cStart, depth + 1).trim().toLowerCase();
            if (candidate && candidate === needle) {
              return getRawCell(targetSheet, r, cStart + colIdxOffset, depth + 1);
            }
          }
        }
        return "";
      }
      if (fn === "IFERROR" && args.length >= 2) {
        const v = evalExpr(args[0], currentSheet, depth + 1);
        return v !== "" ? v : evalExpr(args[1], currentSheet, depth + 1);
      }
    }

    // Simple cell reference
    const ref = parseFullRef(expr, currentSheet);
    if (ref) {
      return getRawCell(ref.sheet, ref.row, ref.col, depth + 1);
    }

    return "";
  };

  return { evalExpr, getRawCell };
}

/**
 * Parses a human page range string such as "1, 3-4" against totalPages (1-based).
 */
export function parsePageRange(raw: string, totalPages: number): Set<number> {
  const s = raw.trim().toLowerCase();
  if (!s || s === "all") {
    return new Set(Array.from({ length: totalPages }, (_, i) => i + 1));
  }
  const out = new Set<number>();
  for (const part of s.split(",")) {
    const token = part.trim();
    const range = token.match(/^(\d+)\s*-\s*(\d+)$/);
    if (range) {
      const a = Math.max(1, parseInt(range[1], 10));
      const b = Math.min(totalPages, parseInt(range[2], 10));
      for (let i = Math.min(a, b); i <= Math.max(a, b); i++) out.add(i);
    } else if (/^\d+$/.test(token)) {
      const n = parseInt(token, 10);
      if (n >= 1 && n <= totalPages) out.add(n);
    }
  }
  return out;
}

export interface RenderFormsOptions {
  profile: WorkbookProfile;
  sourceBuffer: ArrayBuffer;
  selectedSheetNames: string[];
  /** Optional per-record sheet list override (e.g. Funds Provider vs Dependent packets) */
  sheetNamesByRecordId?: Record<string, string[]>;
  records: PrintableApplicantRecord[];
  combineJointRecords: boolean;
  config: FormPrintConfig;
  /** Per-sheet set of fieldIds (cell address e.g. "B4") the operator chose to Skip / keep blank */
  excludedFieldsBySheet?: Record<string, Set<string>>;
  /** Genuine OpenXML cell styles, widths, heights, and embedded logos extracted read-only */
  visualsBySheet?: Record<string, WorkbookSheetVisuals>;
}

/**
 * Renders selected Excel workbook sheets into paginated, previewable HTML table models
 * with live formula evaluation, strict blank preservation, and one-click per-form/per-field filtering — 100% offline.
 */
export function renderWorkbookFormsPreview(opts: RenderFormsOptions): RenderedFormPage[] {
  const {
    profile,
    sourceBuffer,
    selectedSheetNames,
    sheetNamesByRecordId,
    records,
    combineJointRecords,
    config,
    excludedFieldsBySheet,
    visualsBySheet,
  } = opts;
  if (selectedSheetNames.length === 0) return [];

  const wb = XLSX.read(sourceBuffer.slice(0), {
    type: "array",
    cellFormula: true,
    cellStyles: true,
    sheetStubs: true,
  });

  const masterInfo = profile.sheets.find((s) => s.name === profile.masterSheetName);
  const masterWs = wb.Sheets[profile.masterSheetName];
  const masterRange = masterWs?.["!ref"] ? XLSX.utils.decode_range(masterWs["!ref"]) : null;
  const baseMasterLastRow = masterRange ? masterRange.e.r : profile.headerRow;

  const effectiveRecords: (PrintableApplicantRecord | null)[] =
    records.length === 0
      ? [null]
      : combineJointRecords
      ? [records[0]]
      : records;

  // Map role -> record for multi-person / joint form auto-binding
  const recordByRole = new Map<ApplicantRole, PrintableApplicantRecord>();
  for (const rec of records) {
    if (!recordByRole.has(rec.role)) recordByRole.set(rec.role, rec);
  }

  const pages: RenderedFormPage[] = [];
  let pageNumber = 1;

  for (const primaryRec of effectiveRecords) {
    const injectedRowIdx = primaryRec ? Math.max(profile.headerRow, baseMasterLastRow) : null;
    const injectedCols = buildInjectedMasterValues(masterInfo, primaryRec);
    // Isolate previewed form formulas to the single selected record so old workbook rows never mix with new extracted data!
    const evaluator = createFormulaEvaluator(
      wb,
      profile.masterSheetName,
      profile.headerRow,
      injectedRowIdx,
      injectedCols,
      Boolean(primaryRec && !combineJointRecords) || Boolean(primaryRec && records.length === 1)
    );

    const recordSheetList =
      primaryRec && sheetNamesByRecordId?.[primaryRec.id]
        ? sheetNamesByRecordId[primaryRec.id]
        : selectedSheetNames;

    for (const sheetName of recordSheetList) {
      const ws = wb.Sheets[sheetName];
      if (!ws) continue;
      const sheetInfo = profile.sheets.find((s) => s.name === sheetName);
      const sheetVisuals = visualsBySheet?.[sheetName] || sheetInfo?.visuals;
      const ref = ws["!ref"];
      const range = ref ? XLSX.utils.decode_range(ref) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
      const printSetup = sheetVisuals?.printSetup;
      const useExcelPrint = config.useExcelPrintSetup !== false;
      let startRow = 0;
      let startCol = 0;
      let maxRow = Math.min(
        Math.max(range.e.r, sheetName === profile.masterSheetName && injectedRowIdx !== null ? injectedRowIdx : 0),
        260
      );
      let maxCol = Math.min(range.e.c, 80);

      // Respect Excel's defined Print_Area strictly when using Excel print setup
      if (useExcelPrint && printSetup?.printArea && !isMasterSheetName(sheetName, profile.masterSheetName)) {
        try {
          const pa = XLSX.utils.decode_range(printSetup.printArea);
          startRow = Math.max(0, pa.s.r);
          startCol = Math.max(0, pa.s.c);
          maxRow = Math.min(Math.max(startRow, pa.e.r), 260);
          maxCol = Math.min(Math.max(startCol, pa.e.c), 80);
        } catch {
          // Ignore malformed print area
        }
      }

      // Build merge map
      const mergeCover = new Map<string, { colSpan: number; rowSpan: number }>();
      const mergeHidden = new Set<string>();
      const merges = ws["!merges"] || [];
      for (const mg of merges) {
        if (mg.s.r > maxRow || mg.s.c > maxCol || mg.e.r < startRow || mg.e.c < startCol) continue;
        const sr = Math.max(mg.s.r, startRow);
        const sc = Math.max(mg.s.c, startCol);
        const er = Math.min(mg.e.r, maxRow);
        const ec = Math.min(mg.e.c, maxCol);
        mergeCover.set(`${sr}:${sc}`, { colSpan: ec - sc + 1, rowSpan: er - sr + 1 });
        for (let r = sr; r <= er; r++) {
          for (let c = sc; c <= ec; c++) {
            if (r === sr && c === sc) continue;
            mergeHidden.add(`${r}:${c}`);
          }
        }
      }

      // Column widths normalized proportionally from OpenXML <col width> first, then SheetJS wch metadata
      const colMeta = ws["!cols"] || [];
      const colWidths: number[] = [];
      for (let c = startCol; c <= maxCol; c++) {
        const wch =
          sheetVisuals?.colWidthsChars?.[c] ??
          colMeta[c]?.wch ??
          sheetVisuals?.defaultColWidthChars;
        colWidths.push(wch ? Math.max(18, Math.min(540, Math.round(wch * 7.6 + 5))) : 96);
      }

      // Map configured formSlots for instant slot-based value injection
      const slotMap = new Map<string, { fieldKey: string; labelText: string }>();
      if (sheetInfo) {
        for (const sl of sheetInfo.formSlots) {
          if (sl.suggestedFieldKey && !sl.hasFormula && sl.enabled) {
            slotMap.set(sl.cellAddress.toUpperCase(), {
              fieldKey: sl.suggestedFieldKey,
              labelText: sl.labelText,
            });
          }
        }
      }

      const renderedRows: RenderedSheetCell[][] = [];
      const isMaster = sheetName === profile.masterSheetName;

      for (let r = startRow; r <= maxRow; r++) {
        const rowCells: RenderedSheetCell[] = [];
        let rowHasContent = false;

        for (let c = startCol; c <= maxCol; c++) {
          const posKey = `${r}:${c}`;
          if (mergeHidden.has(posKey)) continue;

          const addr = XLSX.utils.encode_cell({ r, c });
          const cellObj = ws[addr] as XLSX.CellObject | undefined;
          const cover = mergeCover.get(posKey) || { colSpan: 1, rowSpan: 1 };

          let text = "";
          let isFormulaResult = false;

          if (cellObj?.f) {
            text = evaluator.evalExpr(cellObj.f, sheetName, 0);
            isFormulaResult = true;
            // Only fall back to cached workbook value if we are NOT isolating a single newly selected record
            if (!text && !primaryRec && cellObj.w !== undefined) text = String(cellObj.w);
          } else if (
            isMaster &&
            injectedRowIdx !== null &&
            r === injectedRowIdx &&
            injectedCols.has(c)
          ) {
            text = injectedCols.get(c) ?? "";
            isFormulaResult = true;
          } else if (slotMap.has(addr.toUpperCase()) && config.autoFillFormSlots && primaryRec) {
            const slot = slotMap.get(addr.toUpperCase())!;
            const isBlockedSlot =
              NON_FILLABLE_FORM_LABEL_RE.test(slot.labelText) ||
              NON_FILLABLE_URDU_LABEL_RE.test(slot.labelText);
            if (!isBlockedSlot) {
              const role = combineJointRecords
                ? detectSlotApplicantRole(slot.labelText, primaryRec.role)
                : primaryRec.role;
              const targetRec = recordByRole.get(role) || primaryRec;
              text = resolveValueForLabelOrKey(targetRec, slot.labelText, slot.fieldKey);
              isFormulaResult = Boolean(text);
            }
            if (!text && cellObj?.w !== undefined) text = String(cellObj.w);
          } else if (cellObj) {
            text = cellObj.w !== undefined ? String(cellObj.w) : cellObj.v !== undefined ? String(cellObj.v) : "";
          }

          // Smart fallback: if this is an empty value cell immediately to the right of a plain label on a Form sheet
          if (
            !text.trim() &&
            !isMaster &&
            config.autoFillFormSlots &&
            primaryRec &&
            c > 0 &&
            !(cellObj?.f)
          ) {
            const leftAddr = XLSX.utils.encode_cell({ r, c: c - 1 });
            const leftObj = ws[leftAddr] as XLSX.CellObject | undefined;
            const leftText = leftObj?.w !== undefined ? String(leftObj.w) : leftObj?.v !== undefined ? String(leftObj.v) : "";
            if (leftText.trim() && !leftObj?.f) {
              const matchedKey = matchFieldKeyForPlainLabel(leftText);
              if (matchedKey) {
                const role = combineJointRecords
                  ? detectSlotApplicantRole(leftText, primaryRec.role)
                  : primaryRec.role;
                const targetRec = recordByRole.get(role) || primaryRec;
                const candidate = resolveValueForLabelOrKey(targetRec, leftText, matchedKey);
                if (candidate) {
                  text = candidate;
                  isFormulaResult = true;
                }
              }
            }
          }

          let cellFieldId: string | undefined;
          let cellFieldLabel: string | undefined;
          let isExcluded = false;

          if (!isMaster && (isFormulaResult || slotMap.has(addr.toUpperCase()))) {
            const addrUpper = addr.toUpperCase();
            cellFieldId = addrUpper;
            if (slotMap.has(addrUpper)) {
              cellFieldLabel = slotMap.get(addrUpper)!.labelText;
            } else if (c > 0) {
              const leftAddr = XLSX.utils.encode_cell({ r, c: c - 1 });
              const leftObj = ws[leftAddr] as XLSX.CellObject | undefined;
              const leftText = leftObj?.w !== undefined ? String(leftObj.w) : leftObj?.v !== undefined ? String(leftObj.v) : "";
              cellFieldLabel = leftText.trim() || addrUpper;
            } else {
              cellFieldLabel = addrUpper;
            }
          } else if (!isMaster && !cellObj?.f && c > 0) {
            const leftAddr = XLSX.utils.encode_cell({ r, c: c - 1 });
            const leftObj = ws[leftAddr] as XLSX.CellObject | undefined;
            const leftText = leftObj?.w !== undefined ? String(leftObj.w) : leftObj?.v !== undefined ? String(leftObj.v) : "";
            if (leftText.trim() && !leftObj?.f && matchFieldKeyForPlainLabel(leftText)) {
              cellFieldId = addr.toUpperCase();
              cellFieldLabel = leftText.trim();
            }
          }

          const sheetExcluded = excludedFieldsBySheet?.[sheetName];
          if (cellFieldId && sheetExcluded?.has(cellFieldId)) {
            isExcluded = true;
            text = "";
            isFormulaResult = false;
          }

          if (text.trim() !== "") rowHasContent = true;

          const cellStyle = sheetVisuals?.cellStyleByAddr?.[addr.toUpperCase()];
          const hasExplicitStyle = Boolean(
            cellStyle &&
              (cellStyle.fillColor ||
                cellStyle.bold ||
                cellStyle.borderTop ||
                cellStyle.borderRight ||
                cellStyle.borderBottom ||
                cellStyle.borderLeft ||
                cellStyle.color)
          );

          const isHeaderRow = isMaster && r === profile.headerRow - 1;
          const isTitleRow =
            !isMaster &&
            r === 0 &&
            (cover.colSpan > 1 || (maxCol <= 3 && c === 0 && text === text.toUpperCase() && text.length >= 6));
          const isLabel =
            !isMaster &&
            !isTitleRow &&
            !isFormulaResult &&
            c % 2 === 0 &&
            Boolean(text.trim()) &&
            text.length < 48;
          const isNumeric =
            Boolean(text.trim()) &&
            /^[\d,.\-]+$/.test(text.trim()) &&
            !/^0\d+/.test(text.trim()) &&
            text.length < 14;
          const isRtl = hasUrdu(text);

          const resolvedAlign =
            cellStyle?.align ||
            (isTitleRow ? "center" : isNumeric ? "right" : isRtl ? "right" : "left");

          rowCells.push({
            row: r,
            col: c,
            colSpan: cover.colSpan,
            rowSpan: cover.rowSpan,
            text,
            isHeader: isHeaderRow,
            isLabel: hasExplicitStyle ? false : isLabel,
            isFormulaResult,
            align: resolvedAlign,
            isRtl,
            isBold: Boolean(cellStyle?.bold) || isHeaderRow || isTitleRow || isLabel,
            isTitleRow: hasExplicitStyle ? false : isTitleRow,
            style: cellStyle,
            fieldId: cellFieldId,
            fieldLabel: cellFieldLabel,
            isExcluded,
          });
        }

        const hasRowImages = Boolean(sheetVisuals?.images?.some((img) => img.fromRow === r));
        if (config.includeEmptyRows || rowHasContent || r === 0 || hasRowImages) {
          renderedRows.push(rowCells);
        }
      }

      pages.push({
        id: `${primaryRec?.id || "sheet"}-${sheetName}-${pageNumber}`,
        pageNumber,
        sheetName,
        sheetRole: sheetInfo?.role || "other",
        recordId: primaryRec?.id || "default",
        recordLabel: primaryRec
          ? combineJointRecords && records.length > 1
            ? `${records.length} Joint Applicants (${primaryRec.label})`
            : primaryRec.label
          : "Workbook defaults",
        applicantRole: primaryRec
          ? combineJointRecords && records.length > 1
            ? "Joint Packet"
            : primaryRec.role
          : "Template",
        sourceFile: primaryRec?.sourceFile || profile.fileName,
        colWidths,
        colWidthsChars: sheetVisuals?.colWidthsChars,
        rowHeightsPt: sheetVisuals?.rowHeightsPt,
        images: sheetVisuals?.images,
        maxCol,
        startCol,
        printSetup,
        rows: renderedRows,
      });
      pageNumber += 1;
    }
  }

  return pages;
}

// ---------- Standalone HTML document builder for Print / Electron PDF ----------

function escapeHtml(text: string): string {
  return String(text ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

const MARGIN_CSS: Record<FormPrintConfig["margins"], string> = {
  narrow: "8mm",
  normal: "13mm",
  wide: "20mm",
};

export function borderEdgeToCss(
  edge: WorkbookBorderEdge | undefined,
  fallbackCss: string
): string {
  if (!edge) return fallbackCss;
  const color = edge.color || "#334155";
  const st = edge.style.toLowerCase();
  if (st === "thick") return `2.5px solid ${color}`;
  if (st === "medium" || st === "mediumdashed") return `1.75px solid ${color}`;
  if (st === "double") return `3px double ${color}`;
  if (st === "dashed" || st === "dashdot") return `1px dashed ${color}`;
  if (st === "dotted") return `1px dotted ${color}`;
  if (st === "hair") return `0.75px solid ${color}`;
  return `1px solid ${color}`;
}

export function computeImageOffsetRect(
  img: WorkbookEmbeddedImage,
  page: RenderedFormPage
): { leftPct: number; topPx: number; widthPx: number; heightPx: number } {
  const totalWidth = Math.max(
    200,
    page.colWidths.reduce((acc, w) => acc + w, 0)
  );
  let leftPx = 0;
  const relFromCol = Math.max(0, img.fromCol - (page.startCol || 0));
  for (let c = 0; c < Math.min(relFromCol, page.colWidths.length); c++) {
    leftPx += page.colWidths[c] || 100;
  }

  // Approximate top position from rendered rows up to img.fromRow
  let topPx = 0;
  for (const row of page.rows) {
    const rIdx = row[0]?.row ?? 0;
    if (rIdx >= img.fromRow) break;
    const pt = page.rowHeightsPt?.[rIdx];
    topPx += pt ? Math.max(18, Math.round(pt * 1.33)) : 24;
  }

  const widthPx = img.widthPx ?? 120;
  const heightPx = img.heightPx ?? 48;
  const rawLeftPct = (leftPx / totalWidth) * 100;
  const maxLeftPct = Math.max(0, 100 - (widthPx / totalWidth) * 100);
  const leftPct = Math.max(0, Math.min(maxLeftPct, rawLeftPct));

  return { leftPct, topPx, widthPx, heightPx };
}

function isMasterSheetName(sheetName: string, masterSheetName: string): boolean {
  return sheetName === masterSheetName;
}

export function buildPrintableDocumentHtml(
  pages: RenderedFormPage[],
  config: FormPrintConfig,
  workbookName: string
): string {
  const defaultMargin = MARGIN_CSS[config.margins];
  const useExcelPrint = config.useExcelPrintSetup !== false;
  const pageRules: string[] = [];

  const pagesHtml = pages
    .map((page, idx) => {
      const ps = useExcelPrint ? page.printSetup : undefined;
      const effectivePaper = ps?.paperSize || config.paperSize;
      const effectiveOrientation = ps?.orientation || config.orientation;
      const effectiveMargin = ps?.marginsIn
        ? `${ps.marginsIn.top}in ${ps.marginsIn.right}in ${ps.marginsIn.bottom}in ${ps.marginsIn.left}in`
        : defaultMargin;
      const effectiveGridlines =
        typeof ps?.showGridlines === "boolean" ? ps.showGridlines : config.showGridlines;
      const fallbackBorder = effectiveGridlines ? "1px solid #cbd5e1" : "1px solid transparent";
      const pageRuleName = `sheet_page_${idx}`;
      pageRules.push(
        `@page ${pageRuleName} { size: ${effectivePaper} ${effectiveOrientation}; margin: ${effectiveMargin}; }`
      );
      const fitWidth = ps?.fitToPage
        ? (ps.fitToWidth ?? 1) > 0
        : config.fitToWidth;
      const fontScale =
        !ps?.fitToPage && ps?.scale && ps.scale !== 100
          ? `${Math.max(7, Math.min(13, Math.round(10 * (ps.scale / 100) * 10) / 10))}px`
          : fitWidth
          ? "10px"
          : "11px";
      const headerHtml = config.showHeaderFooter
        ? `<div class="sheet-meta">
            <span class="meta-title">${escapeHtml(config.headerTitle || page.sheetName.replace(/_/g, " "))}</span>
            <span class="meta-sub">${escapeHtml(page.applicantRole)} · ${escapeHtml(page.recordLabel)}</span>
          </div>`
        : "";

      const totalWidthPx = Math.max(
        1,
        page.colWidths.reduce((acc, w) => acc + w, 0)
      );
      const colgroupHtml = `<colgroup>${page.colWidths
        .map((w) =>
          fitWidth
            ? `<col style="width:${((w / totalWidthPx) * 100).toFixed(2)}%;" />`
            : `<col style="width:${w}px;" />`
        )
        .join("")}</colgroup>`;

      const imagesHtml = (page.images || [])
        .map((img) => {
          const rect = computeImageOffsetRect(img, page);
          return `<img src="${img.dataUrl}" alt="" class="sheet-drawing" style="left:${rect.leftPct.toFixed(2)}%;top:${rect.topPx}px;width:${rect.widthPx}px;height:${rect.heightPx}px;" />`;
        })
        .join("");

      const rowsHtml = page.rows
        .map((row) => {
          const excelRowIdx = row[0]?.row;
          const rowHt =
            typeof excelRowIdx === "number" ? page.rowHeightsPt?.[excelRowIdx] : undefined;
          const rowStyleAttr = rowHt ? ` style="height:${rowHt}pt;"` : "";

          const cellsHtml = row
            .map((cell) => {
              const classes = [
                cell.isTitleRow ? "cell-title" : "",
                cell.isHeader ? "cell-header" : "",
                cell.isLabel ? "cell-label" : "",
                cell.isFormulaResult ? "cell-value" : "",
              ]
                .filter(Boolean)
                .join(" ");
              const dir = cell.isRtl ? "rtl" : "ltr";
              const colAttr = cell.colSpan > 1 ? ` colspan="${cell.colSpan}"` : "";
              const rowAttr = cell.rowSpan > 1 ? ` rowspan="${cell.rowSpan}"` : "";

              const st = cell.style;
              const inlineStyles: string[] = [
                `text-align:${cell.align}`,
                `direction:${dir}`,
              ];
              if (st?.fillColor) inlineStyles.push(`background-color:${st.fillColor}`);
              if (st?.color) inlineStyles.push(`color:${st.color}`);
              if (st?.bold || cell.isBold) inlineStyles.push("font-weight:700");
              if (st?.italic) inlineStyles.push("font-style:italic");
              if (st?.fontSize) inlineStyles.push(`font-size:${Math.max(8, Math.min(20, st.fontSize))}pt`);
              if (st?.verticalAlign) inlineStyles.push(`vertical-align:${st.verticalAlign}`);
              if (st?.wrapText === false) {
                inlineStyles.push("white-space:nowrap");
              } else {
                inlineStyles.push("white-space:pre-wrap");
              }
              if (st?.borderTop || st?.borderRight || st?.borderBottom || st?.borderLeft) {
                inlineStyles.push(`border-top:${borderEdgeToCss(st.borderTop, fallbackBorder)}`);
                inlineStyles.push(`border-right:${borderEdgeToCss(st.borderRight, fallbackBorder)}`);
                inlineStyles.push(`border-bottom:${borderEdgeToCss(st.borderBottom, fallbackBorder)}`);
                inlineStyles.push(`border-left:${borderEdgeToCss(st.borderLeft, fallbackBorder)}`);
              } else {
                inlineStyles.push(`border:${fallbackBorder}`);
              }

              return `<td${colAttr}${rowAttr} class="${classes}" style="${inlineStyles.join(";")};">${escapeHtml(cell.text) || "&nbsp;"}</td>`;
            })
            .join("");
          return `<tr${rowStyleAttr}>${cellsHtml}</tr>`;
        })
        .join("");

      const footerHtml = config.showHeaderFooter
        ? `<div class="sheet-footer">
            <span>${escapeHtml(workbookName)} — ${escapeHtml(page.sheetName)}</span>
            <span>Page ${page.pageNumber} · Generated offline by SheetBridge</span>
          </div>`
        : "";

      const tableCenterStyle = ps?.horizontalCentered ? "margin:0 auto;" : "";
      const tableWidthStyle = fitWidth ? "width:100%;" : `width:${totalWidthPx}px;`;
      const tableInlineStyle = `font-size:${fontScale};${tableWidthStyle}table-layout:fixed;${tableCenterStyle}`;

      return `<section class="print-page" style="page:${pageRuleName};">
        ${headerHtml}
        <div class="sheet-stage">
          ${imagesHtml}
          <table class="form-table" style="${tableInlineStyle}">${colgroupHtml}<tbody>${rowsHtml}</tbody></table>
        </div>
        ${footerHtml}
      </section>`;
    })
    .join("");

  return `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <title>${escapeHtml(config.headerTitle || workbookName)} — Forms PDF</title>
  <style>
    @page {
      size: ${config.paperSize} ${config.orientation};
      margin: ${defaultMargin};
    }
    ${pageRules.join("\n    ")}
    * { box-sizing: border-box; }
    body {
      margin: 0;
      padding: 0;
      font-family: "Segoe UI", "Jameel Noori Nastaleeq", "Noto Nastaliq Urdu", "Noto Naskh Arabic", "Urdu Typesetting", Tahoma, Arial, sans-serif;
      color: #0f172a;
      background: #ffffff;
      -webkit-print-color-adjust: exact;
      print-color-adjust: exact;
    }
    .print-page {
      page-break-after: always;
      break-after: page;
      padding: 0;
      margin: 0;
    }
    .print-page:last-child {
      page-break-after: auto;
      break-after: auto;
    }
    @media print {
      html, body { margin: 0 !important; padding: 0 !important; }
      .print-page { margin: 0 !important; padding: 0 !important; }
    }
    .sheet-stage {
      position: relative;
      width: 100%;
    }
    .sheet-drawing {
      position: absolute;
      object-fit: contain;
      pointer-events: none;
      z-index: 2;
    }
    .sheet-meta {
      display: flex;
      justify-content: space-between;
      align-items: baseline;
      border-bottom: 2px solid #106c43;
      padding-bottom: 5px;
      margin-bottom: 10px;
    }
    .meta-title {
      font-size: 13px;
      font-weight: 700;
      color: #0f172a;
    }
    .meta-sub {
      font-size: 10px;
      color: #475569;
    }
    .form-table {
      border-collapse: collapse;
    }
    .form-table td {
      padding: 2px 4px;
      vertical-align: middle;
      word-break: normal;
      overflow-wrap: break-word;
    }
    .cell-title {
      background: #ecfdf3;
      color: #14532d;
      font-size: 12px;
      font-weight: 700;
      padding: 7px 8px;
      border-bottom: 1.5px solid #106c43;
    }
    .cell-header {
      background: #f1f5f9;
      color: #0f172a;
      font-weight: 700;
    }
    .cell-label {
      background: #f8fafc;
      color: #334155;
      font-weight: 600;
    }
    .cell-value {
      color: #0f172a;
      font-weight: 500;
    }
    .sheet-footer {
      display: flex;
      justify-content: space-between;
      font-size: 9px;
      color: #64748b;
      border-top: 1px solid #e2e8f0;
      margin-top: 12px;
      padding-top: 5px;
    }
  </style>
</head>
<body>${pagesHtml}</body>
</html>`;
}

/**
 * Triggers native browser/Electron printing via a hidden iframe (never uses window.open).
 */
export function printHtmlViaHiddenFrame(html: string): Promise<void> {
  return new Promise((resolve) => {
    const iframe = document.createElement("iframe");
    iframe.setAttribute("aria-hidden", "true");
    iframe.style.position = "fixed";
    iframe.style.right = "0";
    iframe.style.bottom = "0";
    iframe.style.width = "0";
    iframe.style.height = "0";
    iframe.style.border = "0";
    document.body.appendChild(iframe);

    const cleanup = () => {
      window.setTimeout(() => {
        if (iframe.parentNode) iframe.parentNode.removeChild(iframe);
        resolve();
      }, 600);
    };

    iframe.onload = () => {
      try {
        iframe.contentWindow?.focus();
        iframe.contentWindow?.print();
      } catch {
        // Silently ignore if print dialog blocked by host iframe policy
      }
      cleanup();
    };

    const doc = iframe.contentWindow?.document;
    if (doc) {
      doc.open();
      doc.write(html);
      doc.close();
    } else {
      cleanup();
    }
  });
}

/**
 * Exports a clean .xlsx containing only the selected rendered form sheets with evaluated values.
 */
export function exportSelectedPagesAsXlsx(pages: RenderedFormPage[], fileName: string): void {
  const wb = XLSX.utils.book_new();
  const usedNames = new Set<string>();

  for (const page of pages) {
    const aoa: string[][] = page.rows.map((r) => r.map((c) => c.text));
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws["!cols"] = page.colWidths.map((px) => ({ wch: Math.max(10, Math.round(px / 7)) }));

    let baseName = page.sheetName.slice(0, 26);
    if (pages.length > 1) {
      const roleShort = page.applicantRole.replace(/\s+/g, "").slice(0, 6);
      baseName = `${page.sheetName.slice(0, 20)}_${roleShort}`.slice(0, 28);
    }
    let sheetName = baseName || `Sheet_${page.pageNumber}`;
    let counter = 2;
    while (usedNames.has(sheetName)) {
      sheetName = `${baseName.slice(0, 25)}_${counter}`;
      counter += 1;
    }
    usedNames.add(sheetName);
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
  }

  const out = XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer;
  const blob = new Blob([out], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName.toLowerCase().endsWith(".xlsx") ? fileName : `${fileName}.xlsx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export function getSuggestedPdfFilename(workbookName: string, recordLabel?: string): string {
  const base = workbookName.replace(/\.xlsx$/i, "").replace(/[^a-zA-Z0-9_-]+/g, "_");
  const who = (recordLabel || "Forms").replace(/[^a-zA-Z0-9_-]+/g, "_").slice(0, 28);
  const date = new Date().toISOString().slice(0, 10);
  return `${base}_${who}_${date}.pdf`;
}

export { columnIndexToLetter };
