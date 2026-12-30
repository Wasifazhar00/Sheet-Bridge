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
import {
  cleanAddressText,
  isPresentAddressLine1Label,
  isPresentAddressLine2Label,
  parseFlexibleDate,
  splitAddressIntoTwoLines,
  splitBranchCodeAndName,
} from "./validation";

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
  selectedFieldKeys?: Set<string>;
  lockedExcelCellRefs?: Set<string>;
  excludedPdfCellRefs?: Set<string>;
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
  visibleColIndices?: number[];
  defaultRowHeightPt?: number;
  sheetHasOpenXmlStyles?: boolean;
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
  const fk = (fieldKey || "").toLowerCase();

  // Strict Branch Code vs Branch Name separation
  const isBranchCodeLbl =
    (/\b(branch|br\.?)\s*(code|cd|no\.?|number|#)\b/i.test(normLabel) && !/\bname\b/i.test(normLabel)) ||
    fk === "branch_code";
  if (isBranchCodeLbl) {
    const raw =
      record.values.branch_code ||
      record.values.branch ||
      record.values.branch_name ||
      "";
    return splitBranchCodeAndName(raw).code;
  }

  const isBranchNameLbl =
    (/\b(branch|br\.?)\s*name\b|\bname\s+of\s+(the\s+)?branch\b|\bopening\s+branch\b/i.test(normLabel) &&
      !/\b(code|cd)\b/i.test(normLabel)) ||
    fk === "branch_name";
  if (isBranchNameLbl) {
    const raw =
      record.values.branch_name ||
      record.values.branch ||
      record.values.branch_code ||
      "";
    return splitBranchCodeAndName(raw).name;
  }

  // Strict Current/Present Address Line 1 vs Line 2 separation (never hijack Business/Permanent/Branch addresses)
  const isAddrLine1 =
    isPresentAddressLine1Label(labelOrHeader) ||
    fk === "present_address_1";
  const isAddrLine2 =
    isPresentAddressLine2Label(labelOrHeader) ||
    fk === "present_address_2" ||
    fk === "excel_address_line_2";
  if (isAddrLine1 || isAddrLine2) {
    const explicitL1 = cleanAddressText(
      record.values.present_address_1 ||
        record.values.excel_address_line_1 ||
        (isAddrLine1 ? record.values[fieldKey] ?? "" : "")
    );
    const explicitL2 = cleanAddressText(
      record.values.present_address_2 ||
        record.values.excel_address_line_2 ||
        (isAddrLine2 && fk !== "present_address" ? record.values[fieldKey] ?? "" : "")
    );
    const rawPresent = cleanAddressText(
      record.values.present_address ||
        record.values.present_address_1 ||
        record.values.permanent_address ||
        record.values[fieldKey] ||
        ""
    );
    if (!rawPresent && !explicitL1 && !explicitL2) return "";
    const [split1, split2] = splitAddressIntoTwoLines(rawPresent, 52, true);
    if (isAddrLine1) {
      if (explicitL1) return explicitL1;
      if (explicitL2 && rawPresent && !rawPresent.toLowerCase().includes(explicitL2.toLowerCase())) {
        return rawPresent;
      }
      return split1;
    }
    if (explicitL2 && explicitL2 !== rawPresent) return explicitL2;
    return split2;
  }

  // Strict Opening Date vs Account Title separation
  const isOpeningDateLbl =
    !/\b(dob|birth|issue|expiry|opening\s+branch|title)\b/i.test(normLabel) &&
    (/\b(account\s+opening\s+date|a\/?c\s+opening\s+date|acct\.?\s+opening\s+date|date\s+of\s+(account\s+)?opening|opening\s+date|open\s+date|opened\s+(on|date))\b/i.test(
      normLabel
    ) ||
      fk === "opening_date");
  if (isOpeningDateLbl) {
    const dt = (record.values.opening_date || "").trim();
    return dt && parseFlexibleDate(dt) !== null ? dt : "";
  }

  const isExplicitAccountTitleLabel =
    !/\b(job\s+title|opening|opened|date|dated|branch|number|no\.?)\b/i.test(normLabel) &&
    /\b(title\s+of\s+(the\s+)?account|account\s+title|a\/?c\s+title|act\s+title|عنوان\s*کھاتہ|اکاؤنٹ\s*ٹائٹل)\b/.test(
      normLabel
    );
  if (isExplicitAccountTitleLabel) {
    const title = (record.accountTitle || record.values.title_of_account || "").trim();
    return title && parseFlexibleDate(title) === null ? title : "";
  }

  const isExplicitIndividualNameLabel =
    (/\b(customer\s+name|applicant\s+name|account\s+holder\s+name|holder\s+name|name\s+as\s+per\s+cnic|full\s+name)\b/.test(
      normLabel
    ) ||
      /^name\s*[:\-]?$/i.test(normLabel)) &&
    !/(father|husband|mother|kin|nominee|branch|bank|employer|company|title|officer|manager)/.test(
      normLabel
    );
  if (isExplicitIndividualNameLabel) {
    const individualName = (record.customerName || record.values.name_as_per_cnic || "").trim();
    if (individualName) return individualName;
  }

  if (/(title_of_account|account_title)/.test(fk)) {
    const title = (record.accountTitle || record.values.title_of_account || "").trim();
    return title && parseFlexibleDate(title) === null ? title : "";
  }

  if (fieldKey === "name_as_per_cnic" || /(customer_name|applicant_name|holder_name)/.test(fk)) {
    const individualName = (record.customerName || record.values.name_as_per_cnic || "").trim();
    if (individualName) return individualName;
  }

  const rawOut = (record.values[fieldKey] ?? "").trim();
  if (fk.includes("address") || /\b(address|adress)\b/i.test(normLabel)) {
    return cleanAddressText(rawOut);
  }
  return rawOut;
}

const PREVIEW_PRESERVE_BANK_CONSTANTS = new Set<string>([
  "branch",
  "branch_code",
  "branch_name",
  "currency",
  "opening_officer",
  "opening_date",
]);

function resolvePreviewColumnKey(col: AnalyzedSheetInfo["columns"][number]): string {
  const norm = normalizeForMatching(col.header || "").toLowerCase();
  if (isPresentAddressLine1Label(col.header)) {
    return "present_address_1";
  }
  if (isPresentAddressLine2Label(col.header)) {
    return "present_address_2";
  }
  if (/\b(branch|br\.?)\s*(code|cd|no\.?|number|#)\b|\bbr\.?\s*cd\b/i.test(norm) && !/\bname\b/i.test(norm)) {
    return "branch_code";
  }
  if (/\b(branch|br\.?)\s*name\b|\bname\s+of\s+(the\s+)?branch\b|\bopening\s+branch\b/i.test(norm) && !/\b(code|cd)\b/i.test(norm)) {
    return "branch_name";
  }
  if (!/\b(dob|birth|issue|expiry|opening\s+branch|branch|title)\b/i.test(norm) &&
    /\b(account\s+opening\s+date|a\/?c\s+opening\s+date|opening\s+date|open\s+date)\b/i.test(norm)) {
    return "opening_date";
  }
  if (!/\b(job\s+title|opening|opened|date|dated|number|num|no\.?|branch|iban|swift)\b/i.test(norm) &&
    /\b(title\s+of\s+(the\s+)?account|account\s+title|a\/?c\s+title|acct\.?\s+title)\b|^title$/i.test(norm)) {
    return "title_of_account";
  }
  return col.mappedFieldKey || "";
}

function buildInjectedMasterValues(
  masterSheetInfo: AnalyzedSheetInfo | undefined,
  record: PrintableApplicantRecord | null,
  fallbackSelectedFieldKeys?: Set<string>,
  fallbackLockedExcelCellRefs?: Set<string>,
  fallbackExcludedPdfCellRefs?: Set<string>,
  targetRowNumber?: number
): { cols: Map<number, string>; cells: Map<string, string>; isVerticalKv: boolean; preservedCols: Set<number> } {
  const cols = new Map<number, string>();
  const cells = new Map<string, string>();
  const preservedCols = new Set<number>();
  const isVerticalKv = masterSheetInfo?.layoutKind === "vertical-kv";
  if (!masterSheetInfo || !record) return { cols, cells, isVerticalKv, preservedCols };

  const activeSelection = record.selectedFieldKeys ?? fallbackSelectedFieldKeys;
  const activeLocked = record.lockedExcelCellRefs ?? fallbackLockedExcelCellRefs;
  const activeExcluded = record.excludedPdfCellRefs ?? fallbackExcludedPdfCellRefs;

  for (const col of masterSheetInfo.columns) {
    if (col.isFormulaColumn) continue;
    const effectiveKey = resolvePreviewColumnKey(col);
    if (!effectiveKey) continue;

    const cellRefUpper = col.valueCellAddress
      ? col.valueCellAddress.toUpperCase()
      : targetRowNumber
      ? `${col.letter}${targetRowNumber}`.toUpperCase()
      : "";

    // Explicit Excel-side checkbox lock or PDF-side exclusion keeps the existing cell value in Preview!
    if (cellRefUpper && (activeLocked?.has(cellRefUpper) || activeExcluded?.has(cellRefUpper))) {
      preservedCols.add(col.index);
      continue;
    }

    // Unchecked labels keep their existing Excel sheet value in Preview!
    if (activeSelection) {
      const isExplicitAddrLine =
        effectiveKey === "present_address_1" ||
        effectiveKey === "present_address_2" ||
        effectiveKey === "excel_address_line_1" ||
        effectiveKey === "excel_address_line_2";
      const isAddrL1Header = !isExplicitAddrLine && isPresentAddressLine1Label(col.header);
      const isAddrL2Header = !isExplicitAddrLine && isPresentAddressLine2Label(col.header);
      const isChecked =
        activeSelection.has(effectiveKey) ||
        (col.mappedFieldKey ? activeSelection.has(col.mappedFieldKey) : false) ||
        ((effectiveKey === "branch_code" || effectiveKey === "branch_name") &&
          activeSelection.has("branch")) ||
        (isAddrL1Header &&
          (activeSelection.has("present_address_1") ||
            activeSelection.has("excel_address_line_1") ||
            activeSelection.has("present_address"))) ||
        (isAddrL2Header &&
          (activeSelection.has("present_address_2") ||
            activeSelection.has("excel_address_line_2") ||
            activeSelection.has("present_address")));
      if (!isChecked) {
        preservedCols.add(col.index);
        continue;
      }
    }

    const val = resolveValueForLabelOrKey(record, col.header, effectiveKey);
    if (!val && PREVIEW_PRESERVE_BANK_CONSTANTS.has(effectiveKey)) {
      preservedCols.add(col.index);
      continue;
    }

    if (isVerticalKv && col.rowNumber && typeof col.valueColIndex === "number") {
      cells.set(`${col.rowNumber - 1}:${col.valueColIndex}`, val);
    } else {
      cols.set(col.index, val);
    }
  }
  return { cols, cells, isVerticalKv, preservedCols };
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
  injected: { cols: Map<number, string>; cells: Map<string, string>; isVerticalKv: boolean; preservedCols: Set<number> },
  isolateToSingleRecord: boolean
) {
  const sheetCache = new Map<string, XLSX.WorkSheet>();
  for (const name of wb.SheetNames) {
    sheetCache.set(name, wb.Sheets[name]);
    sheetCache.set(name.toLowerCase(), wb.Sheets[name]);
  }

  const getWs = (name: string): XLSX.WorkSheet | undefined =>
    sheetCache.get(name) || sheetCache.get(name.toLowerCase());

  const dimCache = new Map<XLSX.WorkSheet, { maxRow: number; maxCol: number }>();
  const getRangeDim = (ws: XLSX.WorkSheet): { maxRow: number; maxCol: number } => {
    const cached = dimCache.get(ws);
    if (cached) return cached;
    const ref = ws["!ref"];
    if (!ref) {
      const zero = { maxRow: 0, maxCol: 0 };
      dimCache.set(ws, zero);
      return zero;
    }
    const decoded = XLSX.utils.decode_range(ref);
    if (decoded.e.r <= 2000 && decoded.e.c <= 256) {
      const res = { maxRow: decoded.e.r, maxCol: decoded.e.c };
      dimCache.set(ws, res);
      return res;
    }
    let maxRow = 0;
    let maxCol = 0;
    for (const key of Object.keys(ws)) {
      if (key.startsWith("!")) continue;
      const cell = ws[key] as XLSX.CellObject | undefined;
      if (!cell) continue;
      if (cell.f || (cell.v !== undefined && cell.v !== null && String(cell.v).trim() !== "")) {
        const pos = XLSX.utils.decode_cell(key);
        if (pos.r > maxRow) maxRow = pos.r;
        if (pos.c > maxCol) maxCol = pos.c;
      }
    }
    const res = { maxRow, maxCol };
    dimCache.set(ws, res);
    return res;
  };

  const topLevelCellCache = new Map<string, string>();
  const topLevelExprCache = new Map<string, string>();

  const getRawCell = (sheetName: string, row: number, col: number, depth: number): string => {
    if (depth > 8) return "";
    const cellKey = depth === 0 ? `${sheetName}\0${row}\0${col}` : "";
    if (depth === 0) {
      const cached = topLevelCellCache.get(cellKey);
      if (cached !== undefined) return cached;
    }

    const cacheAndReturn = (val: string): string => {
      if (depth === 0) topLevelCellCache.set(cellKey, val);
      return val;
    };

    const isMaster = sheetName.toLowerCase() === masterSheetName.toLowerCase();
    // Vertical KV Data sheet: resolve exact row:col value cell cleanly without leaking across rows
    if (isMaster && injected.isVerticalKv && injectedRowIndex !== null) {
      const exactKey = `${row}:${col}`;
      if (injected.cells.has(exactKey)) {
        return cacheAndReturn(injected.cells.get(exactKey) ?? "");
      }
    } else if (isMaster && injectedRowIndex !== null && row >= headerRowCount) {
      // Horizontal table Master sheet: isolate checked columns to selected record, keeping unchecked columns preserved
      if ((isolateToSingleRecord || row === injectedRowIndex) && !injected.preservedCols.has(col)) {
        if (injected.cols.has(col)) {
          return cacheAndReturn(injected.cols.get(col) ?? "");
        }
      }
    }

    const ws = getWs(sheetName);
    if (!ws) return cacheAndReturn("");
    const addr = XLSX.utils.encode_cell({ r: row, c: col });
    const cell = ws[addr] as XLSX.CellObject | undefined;
    if (!cell) return cacheAndReturn("");
    if (cell.f) {
      const evaluated = evalExpr(cell.f, sheetName, depth + 1);
      if (evaluated !== "") return cacheAndReturn(evaluated);
    }
    if (cell.w !== undefined && cell.w !== null) return cacheAndReturn(String(cell.w));
    if (cell.v !== undefined && cell.v !== null) return cacheAndReturn(String(cell.v));
    return cacheAndReturn("");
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
      for (let r = 0; r <= limitRow; r++) {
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
      const boundedR2 = Math.min(r2, Math.max(dim.maxRow, r1));
      let count = 0;
      for (let r = r1; r <= boundedR2; r++) {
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
    const ws = getWs(sheet);
    const dim = ws ? getRangeDim(ws) : { maxRow: 0, maxCol: 0 };
    const c1 = colLettersToIndex(std[1].toUpperCase());
    const r1 = parseInt(std[2], 10) - 1;
    const c2 = colLettersToIndex(std[3].toUpperCase());
    const r2 = Math.min(parseInt(std[4], 10) - 1, Math.max(dim.maxRow, r1));
    let total = 0;
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const num = Number(getRawCell(sheet, r, c, depth + 1).replace(/,/g, ""));
        if (Number.isFinite(num)) total += num;
      }
    }
    return total;
  };

  const evalExpr = (raw: string, currentSheet: string, depth: number): string => {
    if (depth > 8) return "";
    const topKey = depth === 0 ? `${currentSheet}\0${raw}` : "";
    if (depth === 0) {
      const cached = topLevelExprCache.get(topKey);
      if (cached !== undefined) return cached;
    }
    const storeExpr = (val: string): string => {
      if (depth === 0) topLevelExprCache.set(topKey, val);
      return val;
    };
    const expr = raw.trim().replace(/^=/, "");
    if (!expr) return storeExpr("");

    // String literal
    if (expr.startsWith('"') && expr.endsWith('"') && !expr.slice(1, -1).includes('"')) {
      return storeExpr(expr.slice(1, -1));
    }

    // Numeric literal
    if (/^-?\d+(?:\.\d+)?$/.test(expr)) {
      return storeExpr(expr);
    }

    // Concatenation operator &
    const concatParts = splitTopLevelConcat(expr);
    if (concatParts.length > 1) {
      return storeExpr(concatParts.map((p) => evalExpr(p, currentSheet, depth + 1)).join(""));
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
      if (fn === "PROPER" && args[0]) {
        return evalExpr(args[0], currentSheet, depth + 1)
          .toLowerCase()
          .replace(/\b([a-z])/g, (m) => m.toUpperCase());
      }
      if (fn === "LEN" && args[0]) {
        return String(evalExpr(args[0], currentSheet, depth + 1).length);
      }
      if (fn === "ISBLANK" && args[0]) {
        return evalExpr(args[0], currentSheet, depth + 1).trim() === "" ? "TRUE" : "FALSE";
      }
      if (fn === "VALUE" && args[0]) {
        const cleaned = evalExpr(args[0], currentSheet, depth + 1).replace(/[,$\s]/g, "");
        const num = Number(cleaned);
        return Number.isFinite(num) ? String(num) : "";
      }
      if (fn === "AND" && args.length > 0) {
        const allTrue = args.every((a) => {
          const val = evalExpr(a, currentSheet, depth + 1).trim().toUpperCase();
          return Boolean(val && val !== "0" && val !== "FALSE");
        });
        return allTrue ? "TRUE" : "FALSE";
      }
      if (fn === "OR" && args.length > 0) {
        const anyTrue = args.some((a) => {
          const val = evalExpr(a, currentSheet, depth + 1).trim().toUpperCase();
          return Boolean(val && val !== "0" && val !== "FALSE");
        });
        return anyTrue ? "TRUE" : "FALSE";
      }
      if (fn === "IF" && args.length >= 2) {
        const cond = args[0];
        // Split on top-level comparison operator outside quoted strings
        let opIdx = -1;
        let opStr = "";
        let inQ = false;
        let parenDepth = 0;
        for (let i = 0; i < cond.length; i++) {
          const ch = cond[i];
          if (ch === '"') { inQ = !inQ; continue; }
          if (inQ) continue;
          if (ch === "(") parenDepth += 1;
          else if (ch === ")") parenDepth -= 1;
          if (parenDepth !== 0) continue;
          const two = cond.slice(i, i + 2);
          if (two === ">=" || two === "<=" || two === "<>" || two === "!=") {
            opIdx = i; opStr = two; break;
          }
          if (ch === "=" || ch === ">" || ch === "<") {
            opIdx = i; opStr = ch; break;
          }
        }
        let truth = false;
        if (opIdx > 0) {
          const left = evalExpr(cond.slice(0, opIdx), currentSheet, depth + 1);
          const right = evalExpr(cond.slice(opIdx + opStr.length), currentSheet, depth + 1);
          const lNum = Number(left.replace(/,/g, ""));
          const rNum = Number(right.replace(/,/g, ""));
          const bothNum = left.trim() !== "" && right.trim() !== "" && Number.isFinite(lNum) && Number.isFinite(rNum);
          if (opStr === "=") truth = left.trim().toLowerCase() === right.trim().toLowerCase();
          else if (opStr === "<>" || opStr === "!=") truth = left.trim().toLowerCase() !== right.trim().toLowerCase();
          else if (opStr === ">=") truth = bothNum ? lNum >= rNum : left >= right;
          else if (opStr === "<=") truth = bothNum ? lNum <= rNum : left <= right;
          else if (opStr === ">") truth = bothNum ? lNum > rNum : left > right;
          else if (opStr === "<") truth = bothNum ? lNum < rNum : left < right;
        } else {
          const val = evalExpr(cond, currentSheet, depth + 1);
          truth = Boolean(val && val !== "0" && val.toUpperCase() !== "FALSE");
        }
        return evalExpr(truth ? args[1] : args[2] || '""', currentSheet, depth + 1);
      }
      if (fn === "NOT" && args[0]) {
        const val = evalExpr(args[0], currentSheet, depth + 1).trim().toUpperCase();
        return !val || val === "0" || val === "FALSE" ? "TRUE" : "FALSE";
      }
      if (fn === "SUBSTITUTE" && args.length >= 3) {
        const text = evalExpr(args[0], currentSheet, depth + 1);
        const oldText = evalExpr(args[1], currentSheet, depth + 1);
        const newText = evalExpr(args[2], currentSheet, depth + 1);
        if (!oldText) return text;
        if (args[3]) {
          const inst = parseInt(evalExpr(args[3], currentSheet, depth + 1), 10);
          if (!Number.isFinite(inst) || inst <= 0) return text;
          let count = 0;
          let idx = 0;
          while ((idx = text.indexOf(oldText, idx)) !== -1) {
            count += 1;
            if (count === inst) {
              return text.slice(0, idx) + newText + text.slice(idx + oldText.length);
            }
            idx += oldText.length;
          }
          return text;
        }
        return text.split(oldText).join(newText);
      }
      if (fn === "ROUND" && args.length >= 1) {
        const num = Number(evalExpr(args[0], currentSheet, depth + 1).replace(/,/g, ""));
        const digits = args[1] ? parseInt(evalExpr(args[1], currentSheet, depth + 1), 10) || 0 : 0;
        if (!Number.isFinite(num)) return "";
        const factor = Math.pow(10, Math.max(0, Math.min(10, digits)));
        return String(Math.round(num * factor) / factor);
      }
      if (fn === "ABS" && args[0]) {
        const num = Number(evalExpr(args[0], currentSheet, depth + 1).replace(/,/g, ""));
        return Number.isFinite(num) ? String(Math.abs(num)) : "";
      }
      if ((fn === "MAX" || fn === "MIN" || fn === "AVERAGE") && args.length > 0) {
        const nums: number[] = [];
        const pushVal = (a: string) => {
          const rawA = a.trim();
          const hasRange = rawA.includes(":");
          if (hasRange) {
            let sheet = currentSheet;
            let rangePart = rawA;
            const bang = rangePart.lastIndexOf("!");
            if (bang >= 0) {
              sheet = unquoteSheetName(rangePart.slice(0, bang));
              rangePart = rangePart.slice(bang + 1);
            }
            const std = rangePart.replace(/\$/g, "").match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
            if (std) {
              const c1 = colLettersToIndex(std[1].toUpperCase());
              const r1 = parseInt(std[2], 10) - 1;
              const c2 = colLettersToIndex(std[3].toUpperCase());
              const wsRange = getWs(sheet);
              const wsDim = wsRange ? getRangeDim(wsRange) : { maxRow: r1, maxCol: c1 };
              const r2 = Math.min(parseInt(std[4], 10) - 1, Math.max(wsDim.maxRow, r1));
              for (let r = r1; r <= r2; r++) {
                for (let c = c1; c <= c2; c++) {
                  const s = getRawCell(sheet, r, c, depth + 1).replace(/,/g, "").trim();
                  if (s !== "" && Number.isFinite(Number(s))) nums.push(Number(s));
                }
              }
            }
          } else {
            const s = evalExpr(rawA, currentSheet, depth + 1).replace(/,/g, "").trim();
            if (s !== "" && Number.isFinite(Number(s))) nums.push(Number(s));
          }
        };
        args.forEach(pushVal);
        if (nums.length === 0) return "";
        const out =
          fn === "MAX"
            ? Math.max(...nums)
            : fn === "MIN"
            ? Math.min(...nums)
            : nums.reduce((a, b) => a + b, 0) / nums.length;
        return Number.isInteger(out) ? String(out) : String(Math.round(out * 100) / 100);
      }
      if (fn === "CHOOSE" && args.length >= 2) {
        const idx = parseInt(evalExpr(args[0], currentSheet, depth + 1), 10);
        if (Number.isFinite(idx) && idx >= 1 && idx < args.length) {
          return evalExpr(args[idx], currentSheet, depth + 1);
        }
        return "";
      }
      if (fn === "TEXT" && args.length >= 2) {
        const rawVal = evalExpr(args[0], currentSheet, depth + 1).trim();
        const fmt = evalExpr(args[1], currentSheet, depth + 1).trim();
        if (!rawVal) return "";
        const fmtLower = fmt.toLowerCase();
        const numVal = Number(rawVal.replace(/,/g, ""));
        // Basic date formatting (handles Excel serial dates and ISO/DMY dates)
        if (/[ymd]/.test(fmtLower) && !/[#0]/.test(fmtLower)) {
          let dt: Date | null = null;
          if (Number.isFinite(numVal) && numVal > 1 && numVal < 100000) {
            dt = new Date(Date.UTC(1899, 11, 30) + numVal * 86400000);
          } else {
            const dmy = rawVal.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
            if (dmy) {
              dt = new Date(Date.UTC(parseInt(dmy[3], 10), parseInt(dmy[2], 10) - 1, parseInt(dmy[1], 10)));
            } else {
              const parsed = Date.parse(rawVal);
              if (!Number.isNaN(parsed)) dt = new Date(parsed);
            }
          }
          if (dt && !Number.isNaN(dt.getTime())) {
            const monthsShort = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
            const dd = String(dt.getUTCDate()).padStart(2, "0");
            const mm = String(dt.getUTCMonth() + 1).padStart(2, "0");
            const yyyy = String(dt.getUTCFullYear());
            const yy = yyyy.slice(-2);
            return fmt
              .replace(/yyyy/gi, yyyy)
              .replace(/yy/gi, yy)
              .replace(/mmm/gi, monthsShort[dt.getUTCMonth()])
              .replace(/mm/gi, mm)
              .replace(/dd/gi, dd);
          }
          return rawVal;
        }
        // Basic numeric formatting
        if (Number.isFinite(numVal)) {
          if (/^0+$/.test(fmt)) {
            return String(Math.round(numVal)).padStart(fmt.length, "0");
          }
          const decMatch = fmt.match(/\.([0#]+)/);
          const decimals = decMatch ? decMatch[1].length : 0;
          const useCommas = fmt.includes(",");
          return numVal.toLocaleString("en-US", {
            minimumFractionDigits: decimals,
            maximumFractionDigits: decimals,
            useGrouping: useCommas,
          });
        }
        return rawVal;
      }
      if (fn === "MATCH" && args.length >= 2) {
        const needle = evalExpr(args[0], currentSheet, depth + 1).trim().toLowerCase();
        let rangeRaw = args[1].trim();
        let targetSheet = currentSheet;
        const bang = rangeRaw.lastIndexOf("!");
        if (bang >= 0) {
          targetSheet = unquoteSheetName(rangeRaw.slice(0, bang));
          rangeRaw = rangeRaw.slice(bang + 1);
        }
        const cleanRange = rangeRaw.replace(/\$/g, "");
        const colOnly = cleanRange.match(/^([A-Z]+):([A-Z]+)$/i);
        const std = cleanRange.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
        const wsTarget = getWs(targetSheet);
        if (wsTarget && (colOnly || std)) {
          const c1 = colLettersToIndex((colOnly ? colOnly[1] : std![1]).toUpperCase());
          const c2 = colLettersToIndex((colOnly ? colOnly[2] : std![3]).toUpperCase());
          const r1 = std ? parseInt(std[2], 10) - 1 : 0;
          const dimMaxR = getRangeDim(wsTarget).maxRow;
          const r2 = std ? Math.min(parseInt(std[4], 10) - 1, Math.max(dimMaxR, r1)) : dimMaxR;
          const isMasterTarget = targetSheet.toLowerCase() === masterSheetName.toLowerCase();
          if (isMasterTarget && isolateToSingleRecord && injectedRowIndex !== null && c1 === c2) {
            return String(headerRowCount - r1 + 1);
          }
          if (r1 === r2) {
            // Horizontal row lookup
            for (let c = c1; c <= c2; c++) {
              const cand = getRawCell(targetSheet, r1, c, depth + 1).trim().toLowerCase();
              if (cand === needle) return String(c - c1 + 1);
            }
          } else {
            // Vertical column lookup
            for (let r = r1; r <= r2; r++) {
              const cand = getRawCell(targetSheet, r, c1, depth + 1).trim().toLowerCase();
              if (cand === needle) return String(r - r1 + 1);
            }
          }
        }
        return "";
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
          const rStart = parseInt(std[2], 10) - 1;
          const rEnd = parseInt(std[4], 10) - 1;
          const cStart = colLettersToIndex(std[1].toUpperCase());
          // Single-row horizontal array INDEX(A1:Z1, n)
          if (rStart === rEnd && !args[2]) {
            return getRawCell(targetSheet, rStart, cStart + Math.max(0, rowNum - 1), depth + 1);
          }
          const c = cStart + Math.max(0, colNum - 1);
          const r = rStart + (rowNum - 1);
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
          const dimMaxR = getRangeDim(wsTarget).maxRow;
          const rEnd = std ? Math.min(parseInt(std[4], 10) - 1, Math.max(dimMaxR, rStart)) : dimMaxR;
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
      return storeExpr(getRawCell(ref.sheet, ref.row, ref.col, depth + 1));
    }

    return storeExpr("");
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
  /** Optional 1-based Master Data row that Form formulas primarily reference */
  targetRowOverride?: number;
  /** Optional checked field keys from Step 2 (unchecked Excel cells remain intact in Preview) */
  selectedFieldKeys?: Set<string>;
  /** Optional explicit Excel cell refs unchecked on the Excel side to keep original Excel values */
  lockedExcelCellRefs?: Set<string>;
  /** Optional explicit cell refs unchecked on the PDF side for shared keys */
  excludedPdfCellRefs?: Set<string>;
}

const parsedWorkbookCache = new WeakMap<ArrayBuffer, XLSX.WorkBook>();

function getReadOnlyWorkbook(sourceBuffer: ArrayBuffer): XLSX.WorkBook {
  let wb = parsedWorkbookCache.get(sourceBuffer);
  if (!wb) {
    wb = XLSX.read(sourceBuffer.slice(0), {
      type: "array",
      cellFormula: true,
      cellStyles: true,
      sheetStubs: true,
    });
    parsedWorkbookCache.set(sourceBuffer, wb);
  }
  return wb;
}

function computePopulatedSheetBounds(
  ws: XLSX.WorkSheet,
  range: XLSX.Range,
  sheetVisuals?: WorkbookSheetVisuals
): { maxRow: number; maxCol: number } {
  if (range.e.r <= 1000 && range.e.c <= 256) {
    return { maxRow: range.e.r, maxCol: range.e.c };
  }
  let maxRow = 0;
  let maxCol = 0;
  for (const key of Object.keys(ws)) {
    if (key.startsWith("!")) continue;
    const cell = ws[key] as XLSX.CellObject | undefined;
    if (!cell) continue;
    if (cell.f || (cell.v !== undefined && cell.v !== null && String(cell.v).trim() !== "")) {
      const pos = XLSX.utils.decode_cell(key);
      if (pos.r > maxRow) maxRow = pos.r;
      if (pos.c > maxCol) maxCol = pos.c;
    }
  }
  if (sheetVisuals?.cellStyleByAddr) {
    for (const addr of Object.keys(sheetVisuals.cellStyleByAddr)) {
      const pos = XLSX.utils.decode_cell(addr);
      if (pos.r <= 50000 && pos.r > maxRow) maxRow = pos.r;
      if (pos.c <= 1024 && pos.c > maxCol) maxCol = pos.c;
    }
  }
  for (const img of sheetVisuals?.images ?? []) {
    const rEnd = img.toRow ?? img.fromRow;
    const cEnd = img.toCol ?? img.fromCol;
    if (rEnd > maxRow) maxRow = rEnd;
    if (cEnd > maxCol) maxCol = cEnd;
  }
  return {
    maxRow: Math.min(range.e.r, maxRow),
    maxCol: Math.min(range.e.c, maxCol),
  };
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

  const wb = getReadOnlyWorkbook(sourceBuffer);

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
    const overrideIdx =
      opts.targetRowOverride && opts.targetRowOverride >= profile.headerRow + 1
        ? opts.targetRowOverride - 1
        : null;
    const injectedRowIdx = primaryRec
      ? overrideIdx !== null
        ? overrideIdx
        : Math.max(0, Math.min(baseMasterLastRow, profile.headerRow))
      : null;
    const injected = buildInjectedMasterValues(
      masterInfo,
      primaryRec,
      opts.selectedFieldKeys,
      opts.lockedExcelCellRefs,
      opts.excludedPdfCellRefs,
      injectedRowIdx !== null ? injectedRowIdx + 1 : undefined
    );
    // Isolate previewed form formulas to the single selected record so old workbook rows never mix with new extracted data!
    const evaluator = createFormulaEvaluator(
      wb,
      profile.masterSheetName,
      profile.headerRow,
      injectedRowIdx,
      injected,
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
      const isMasterSheet = isMasterSheetName(sheetName, profile.masterSheetName);
      const areaList: (string | undefined)[] =
        useExcelPrint && !isMasterSheet && printSetup?.printAreas && printSetup.printAreas.length > 0
          ? printSetup.printAreas
          : useExcelPrint && !isMasterSheet && printSetup?.printArea
          ? [printSetup.printArea]
          : [undefined];

      const hiddenColSet = new Set<number>(sheetVisuals?.hiddenCols || []);
      const hiddenRowSet = new Set<number>(sheetVisuals?.hiddenRows || []);
      const sheetHasOpenXmlStyles =
        Boolean(sheetVisuals?.cellStyleByAddr && Object.keys(sheetVisuals.cellStyleByAddr).length > 0);
      const colMeta = ws["!cols"] || [];
      const merges = ws["!merges"] || [];

      const sheetBounds = computePopulatedSheetBounds(ws, range, sheetVisuals);
      for (const areaStr of areaList) {
      let startRow = 0;
      let startCol = 0;
      let maxRow = Math.max(
        sheetBounds.maxRow,
        sheetName === profile.masterSheetName && injectedRowIdx !== null ? injectedRowIdx : 0
      );
      let maxCol = sheetBounds.maxCol;

      // Respect Excel's defined Print_Area strictly when using Excel print setup
      if (areaStr) {
        try {
          const pa = XLSX.utils.decode_range(areaStr);
          startRow = Math.max(0, pa.s.r);
          startCol = Math.max(0, pa.s.c);
          maxRow = Math.max(startRow, pa.e.r);
          maxCol = Math.max(startCol, pa.e.c);
        } catch {
          // Ignore malformed print area
        }
      }

      // Build merge map accounting for hidden rows/columns so spans match visible grid accurately
      const mergeCover = new Map<string, { colSpan: number; rowSpan: number }>();
      const mergeHidden = new Set<string>();
      for (const mg of merges) {
        if (mg.s.r > maxRow || mg.s.c > maxCol || mg.e.r < startRow || mg.e.c < startCol) continue;
        const sr = Math.max(mg.s.r, startRow);
        const sc = Math.max(mg.s.c, startCol);
        const er = Math.min(mg.e.r, maxRow);
        const ec = Math.min(mg.e.c, maxCol);
        const visibleRows: number[] = [];
        for (let r = sr; r <= er; r++) {
          if (!hiddenRowSet.has(r)) visibleRows.push(r);
        }
        const visibleCols: number[] = [];
        for (let c = sc; c <= ec; c++) {
          if (!hiddenColSet.has(c)) visibleCols.push(c);
        }
        if (visibleRows.length === 0 || visibleCols.length === 0) continue;
        const anchorR = visibleRows[0];
        const anchorC = visibleCols[0];
        mergeCover.set(`${anchorR}:${anchorC}`, {
          colSpan: visibleCols.length,
          rowSpan: visibleRows.length,
        });
        for (const r of visibleRows) {
          for (const c of visibleCols) {
            if (r === anchorR && c === anchorC) continue;
            mergeHidden.add(`${r}:${c}`);
          }
        }
      }

      // OOXML <col width> already includes Excel's +5px cell padding (MDW=7px), whereas SheetJS wch omits it
      const colWidths: number[] = [];
      const visibleColIndices: number[] = [];
      for (let c = startCol; c <= maxCol; c++) {
        if (hiddenColSet.has(c)) continue;
        visibleColIndices.push(c);
        const ooWch = sheetVisuals?.colWidthsChars?.[c];
        const metaWpx = colMeta[c]?.wpx;
        const metaWch = colMeta[c]?.wch;
        const defWch = sheetVisuals?.defaultColWidthChars;
        let px = 64;
        if (typeof ooWch === "number" && ooWch > 0) {
          px = Math.max(2, Math.min(800, Math.round(ooWch * 7)));
        } else if (typeof metaWpx === "number" && metaWpx > 0) {
          px = Math.max(2, Math.min(800, Math.round(metaWpx)));
        } else if (typeof metaWch === "number" && metaWch > 0) {
          px = Math.max(2, Math.min(800, Math.round(metaWch * 7 + 5)));
        } else if (typeof defWch === "number" && defWch > 0) {
          px = Math.max(2, Math.min(800, Math.round(defWch * 7)));
        }
        colWidths.push(px);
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
        if (hiddenRowSet.has(r)) continue;
        const rowCells: RenderedSheetCell[] = [];
        let rowHasContent = false;

        for (let c = startCol; c <= maxCol; c++) {
          if (hiddenColSet.has(c)) continue;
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
            (injected.isVerticalKv
              ? injected.cells.has(`${r}:${c}`)
              : r === injectedRowIdx && injected.cols.has(c))
          ) {
            text = injected.isVerticalKv
              ? injected.cells.get(`${r}:${c}`) ?? ""
              : injected.cols.get(c) ?? "";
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
          const isHeaderRow = isMaster && r === profile.headerRow - 1;
          const isTitleRow =
            !sheetHasOpenXmlStyles &&
            !isMaster &&
            r === 0 &&
            (cover.colSpan > 1 || (maxCol <= 3 && c === 0 && text === text.toUpperCase() && text.length >= 6));
          const isLabel =
            !sheetHasOpenXmlStyles &&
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
            isLabel,
            isFormulaResult,
            align: resolvedAlign,
            isRtl,
            isBold: sheetHasOpenXmlStyles
              ? Boolean(cellStyle?.bold) || isHeaderRow
              : Boolean(cellStyle?.bold) || isHeaderRow || isTitleRow || isLabel,
            isTitleRow,
            style: cellStyle,
            fieldId: cellFieldId,
            fieldLabel: cellFieldLabel,
            isExcluded,
          });
        }

        const hasRowImages = Boolean(sheetVisuals?.images?.some((img) => img.fromRow === r));
        const hasRowBorders = rowCells.some(
          (rc) =>
            rc.style &&
            (rc.style.borderTop || rc.style.borderRight || rc.style.borderBottom || rc.style.borderLeft || rc.style.fillColor)
        );
        // Inside an Excel Print_Area, ALWAYS preserve empty spacer rows so pagination & image anchors match Excel 1:1
        const preserveAllSheetRows = Boolean(areaStr);
        if (
          preserveAllSheetRows ||
          config.includeEmptyRows ||
          rowHasContent ||
          r === startRow ||
          hasRowImages ||
          hasRowBorders
        ) {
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
        visibleColIndices,
        defaultRowHeightPt: sheetVisuals?.defaultRowHeightPt,
        sheetHasOpenXmlStyles,
        printSetup: areaStr && printSetup ? { ...printSetup, printArea: areaStr } : printSetup,
        rows: renderedRows,
      });
      pageNumber += 1;
      }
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
  if (page.visibleColIndices && page.visibleColIndices.length > 0) {
    for (let i = 0; i < page.visibleColIndices.length; i++) {
      if (page.visibleColIndices[i] >= img.fromCol) break;
      leftPx += page.colWidths[i] || 88;
    }
  } else {
    const relFromCol = Math.max(0, img.fromCol - (page.startCol || 0));
    for (let c = 0; c < Math.min(relFromCol, page.colWidths.length); c++) {
      leftPx += page.colWidths[c] || 88;
    }
  }

  // Exact vertical offset in CSS px using real Excel row heights (96/72 px per pt) without inflating spacer rows
  let topPx = 0;
  for (const row of page.rows) {
    const rIdx = row[0]?.row ?? 0;
    if (rIdx >= img.fromRow) break;
    const pt = page.rowHeightsPt?.[rIdx] ?? page.defaultRowHeightPt;
    topPx += pt ? pt * (96 / 72) : 20;
  }

  const widthPx = img.widthPx ?? 120;
  const heightPx = img.heightPx ?? 48;
  const rawLeftPct = (leftPx / totalWidth) * 100;
  const maxLeftPct = Math.max(0, 100 - (widthPx / totalWidth) * 100);
  const leftPct = Math.max(0, Math.min(maxLeftPct, rawLeftPct));

  return { leftPct, topPx: Math.round(topPx), widthPx, heightPx };
}

function isMasterSheetName(sheetName: string, masterSheetName: string): boolean {
  return sheetName === masterSheetName;
}

export function getPaperDimensionsPx(
  paperSize: FormPrintConfig["paperSize"],
  orientation: FormPrintConfig["orientation"]
): { widthPx: number; minHeightPx: number; widthCss: string; minHeightCss: string } {
  const base =
    paperSize === "Letter"
      ? { wIn: 8.5, hIn: 11, wCss: "8.5in", hCss: "11in" }
      : paperSize === "Legal"
      ? { wIn: 8.5, hIn: 14, wCss: "8.5in", hCss: "14in" }
      : { wIn: 210 / 25.4, hIn: 297 / 25.4, wCss: "210mm", hCss: "297mm" };
  const landscape = orientation === "landscape";
  return {
    widthPx: Math.round((landscape ? base.hIn : base.wIn) * 96),
    minHeightPx: Math.round((landscape ? base.wIn : base.hIn) * 96),
    widthCss: landscape ? base.hCss : base.wCss,
    minHeightCss: landscape ? base.wCss : base.hCss,
  };
}

export function buildPrintableDocumentHtml(
  pages: RenderedFormPage[],
  config: FormPrintConfig,
  workbookName: string,
  options?: { previewMode?: boolean }
): string {
  const previewMode = Boolean(options?.previewMode);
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
      // Bank form printouts default to no synthetic gridlines (real Excel borders always render)
      const effectiveGridlines =
        config.showGridlines
          ? true
          : Boolean(ps?.showGridlines === true && config.showGridlines);
      const fallbackBorder = effectiveGridlines ? "1px solid #cbd5e1" : "1px solid transparent";
      const pageRuleName = `sheet_page_${idx}`;
      pageRules.push(
        `@page ${pageRuleName} { size: ${effectivePaper} ${effectiveOrientation}; margin: ${effectiveMargin}; }`
      );
      const paperDims = getPaperDimensionsPx(effectivePaper, effectiveOrientation);
      const marginLeftIn = ps?.marginsIn?.left ?? (config.margins === "narrow" ? 0.3 : config.margins === "wide" ? 0.78 : 0.5);
      const marginRightIn = ps?.marginsIn?.right ?? marginLeftIn;
      const printableWidthPx = Math.max(240, paperDims.widthPx - Math.round((marginLeftIn + marginRightIn) * 96));

      const totalWidthPx = Math.max(
        1,
        page.colWidths.reduce((acc, w) => acc + w, 0)
      );
      const rawPrintZoom =
        useExcelPrint && !ps?.fitToPage && ps?.scale && ps.scale !== 100
          ? Math.max(0.45, Math.min(1.5, ps.scale / 100))
          : 1;
      const scaledTotalWidthPx = totalWidthPx * rawPrintZoom;
      const overflowsPrintable = scaledTotalWidthPx > printableWidthPx + 8;
      // Preserve exact Excel column dimensions without artificial stretching unless sheet exceeds page margins
      const requestedFitWidth = useExcelPrint && ps?.fitToPage ? (ps.fitToWidth ?? 1) > 0 : false;
      const fitWidth = overflowsPrintable || (requestedFitWidth && scaledTotalWidthPx > printableWidthPx);
      const effectiveScale = fitWidth
        ? Math.min(rawPrintZoom, Math.max(0.55, printableWidthPx / Math.max(1, totalWidthPx)))
        : rawPrintZoom;

      const fontScale =
        rawPrintZoom !== 1
          ? `${Math.max(4.5, Math.min(18, Math.round(11 * effectiveScale * 10) / 10))}pt`
          : effectiveScale < 0.99
          ? `${Math.max(6.5, Math.round(10 * effectiveScale * 10) / 10)}px`
          : overflowsPrintable
          ? "9.5px"
          : "10.5px";
      const rowBreakSet = new Set<number>(ps?.rowBreaks || []);
      const headerHtml = config.showHeaderFooter
        ? `<div class="sheet-meta">
            <span class="meta-title">${escapeHtml(config.headerTitle || page.sheetName.replace(/_/g, " "))}</span>
            <span class="meta-sub">${escapeHtml(page.applicantRole)} · ${escapeHtml(page.recordLabel)}</span>
          </div>`
        : "";

      const colgroupHtml = `<colgroup>${page.colWidths
        .map((w) =>
          fitWidth
            ? `<col style="width:${((w / totalWidthPx) * 100).toFixed(4)}%;" />`
            : `<col style="width:${(w * rawPrintZoom).toFixed(2)}px;" />`
        )
        .join("")}</colgroup>`;

      const imagesHtml = (page.images || [])
        .map((img) => {
          const dataUrl = String(img.dataUrl || "").trim();
          if (!/^data:image\/(?:png|jpe?g|gif|webp|bmp);base64,[A-Za-z0-9+/=\s]+$/i.test(dataUrl)) {
            return "";
          }
          const rect = computeImageOffsetRect(img, page);
          const topScaled = Math.round(rect.topPx * effectiveScale);
          const widthScaled = Math.max(1, Math.round(rect.widthPx * effectiveScale));
          const heightScaled = Math.max(1, Math.round(rect.heightPx * effectiveScale));
          return `<img src="${escapeHtml(dataUrl)}" alt="" class="sheet-drawing" style="left:${rect.leftPct.toFixed(2)}%;top:${topScaled}px;width:${widthScaled}px;height:${heightScaled}px;" />`;
        })
        .join("");

      const rowsHtml = page.rows
        .map((row) => {
          const excelRowIdx = row[0]?.row;
          const rawRowHt =
            typeof excelRowIdx === "number"
              ? page.rowHeightsPt?.[excelRowIdx] ?? page.defaultRowHeightPt
              : page.defaultRowHeightPt;
          const rowHt =
            typeof rawRowHt === "number" && effectiveScale < 0.99
              ? Math.max(6, Math.round(rawRowHt * effectiveScale * 10) / 10)
              : rawRowHt;
          const hasManualBreak =
            typeof excelRowIdx === "number" && rowBreakSet.has(excelRowIdx);
          const trStyles: string[] = [];
          if (rowHt) trStyles.push(`height:${rowHt}pt`);
          if (hasManualBreak && !previewMode) {
            trStyles.push("page-break-after:always", "break-after:page");
          }
          const rowStyleAttr = trStyles.length > 0 ? ` style="${trStyles.join(";")};"` : "";

          const cellsHtml = row
            .map((cell, ci) => {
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
              if (st?.underline) inlineStyles.push("text-decoration:underline");
              if (st?.fontName) {
                inlineStyles.push(
                  `font-family:"${escapeHtml(st.fontName)}","Segoe UI","Jameel Noori Nastaleeq","Noto Nastaliq Urdu",Tahoma,Arial,sans-serif`
                );
              }
              if (st?.fontSize) {
                const scaledPt = Math.max(
                  4.5,
                  Math.min(28, Math.round(st.fontSize * (effectiveScale < 0.99 || rawPrintZoom !== 1 ? effectiveScale : 1) * 10) / 10)
                );
                inlineStyles.push(`font-size:${scaledPt}pt`);
              }
              if (st?.verticalAlign) {
                inlineStyles.push(`vertical-align:${st.verticalAlign}`);
              } else if (page.sheetHasOpenXmlStyles) {
                inlineStyles.push("vertical-align:bottom");
              }

              const nextCell = row[ci + 1];
              const nextIsEmptyUnblocked =
                Boolean(nextCell) &&
                nextCell.text.trim() === "" &&
                !nextCell.style?.borderLeft &&
                !st?.borderRight &&
                cell.align !== "right" &&
                cell.align !== "center";
              const cellCleanText = cell.text.trim();
              const isSingleLineShortHeadingOrName =
                cellCleanText.length > 0 &&
                !cellCleanText.includes("\n") &&
                cellCleanText.length <= 48 &&
                (Boolean(st?.underline) ||
                  Boolean(st?.bold || cell.isBold) ||
                  typeof rowHt !== "number" ||
                  rowHt <= 24);
              const allowOverflowAcrossBlankNeighbor =
                nextIsEmptyUnblocked &&
                cell.colSpan === 1 &&
                isSingleLineShortHeadingOrName;

              if (st?.wrapText === true && !allowOverflowAcrossBlankNeighbor) {
                inlineStyles.push("white-space:pre-wrap", "overflow-wrap:break-word");
              } else if (allowOverflowAcrossBlankNeighbor) {
                inlineStyles.push("white-space:nowrap", "overflow:visible", "position:relative", "z-index:1");
              } else {
                const rightBlocked =
                  !nextCell ||
                  nextCell.text.trim() !== "" ||
                  cell.align === "right" ||
                  cell.align === "center" ||
                  Boolean(st?.borderRight);
                inlineStyles.push(
                  "white-space:nowrap",
                  rightBlocked
                    ? "overflow:hidden;text-overflow:clip"
                    : "overflow:visible;position:relative;z-index:1"
                );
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
          const breakGuide =
            previewMode && hasManualBreak
              ? `<tr class="preview-page-break"><td colspan="${Math.max(1, page.colWidths.length)}">Excel Page Break</td></tr>`
              : "";
          return `<tr${rowStyleAttr}>${cellsHtml}</tr>${breakGuide}`;
        })
        .join("");

      const footerHtml = config.showHeaderFooter
        ? `<div class="sheet-footer">
            <span>${escapeHtml(workbookName)} — ${escapeHtml(page.sheetName)}</span>
            <span>Page ${page.pageNumber} · Generated offline by SheetBridge</span>
          </div>`
        : "";

      const tableCenterStyle = ps?.horizontalCentered ? "margin:0 auto;" : "";
      const tableWidthStyle = fitWidth ? "width:100%;" : `width:${Math.round(scaledTotalWidthPx)}px;`;
      const tableInlineStyle = `font-size:${fontScale};${tableWidthStyle}table-layout:fixed;${tableCenterStyle}`;

      const sectionInline = previewMode
        ? `width:${paperDims.widthCss};min-height:${paperDims.minHeightCss};padding:${effectiveMargin};background:#ffffff;margin:0 auto;box-shadow:0 1px 4px rgba(15,23,42,0.12);border:1px solid #cbd5e1;overflow:visible;`
        : `page:${pageRuleName};`;

      return `<section class="print-page" style="${sectionInline}">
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
      padding: ${previewMode ? "12px" : "0"};
      font-family: "Segoe UI", "Jameel Noori Nastaleeq", "Noto Nastaliq Urdu", "Noto Naskh Arabic", "Urdu Typesetting", Tahoma, Arial, sans-serif;
      color: #0f172a;
      background: ${previewMode ? "transparent" : "#ffffff"};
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
    .preview-page-break td {
      padding: 2px 0 !important;
      border-top: 2px dashed #0ea5e9 !important;
      border-right: none !important;
      border-bottom: none !important;
      border-left: none !important;
      background: #f0f9ff !important;
      color: #0369a1 !important;
      font-size: 8px !important;
      font-weight: 600 !important;
      text-align: center !important;
      letter-spacing: 0.04em;
    }
    @media print {
      html, body { margin: 0 !important; padding: 0 !important; background: #ffffff !important; }
      .print-page {
        margin: 0 !important;
        padding: 0 !important;
        border: none !important;
        box-shadow: none !important;
        width: auto !important;
        min-height: 0 !important;
      }
      .preview-page-break { display: none !important; }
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
      padding: 0px 2px;
      vertical-align: middle;
      line-height: 1.15;
      word-break: normal;
      overflow-wrap: normal;
    }
    .cell-title {
      background: #ecfdf3;
      color: #14532d;
      font-size: 12px;
      font-weight: 700;
      padding: 2px 4px;
      border-bottom: 1.5px solid #106c43;
    }
    .cell-header {
      background: #f1f5f9;
      color: #0f172a;
      font-weight: 700;
    }
    .cell-label {
      color: inherit;
    }
    .cell-value {
      color: inherit;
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
    iframe.style.left = "-10000px";
    iframe.style.top = "0";
    iframe.style.width = "794px";
    iframe.style.height = "1123px";
    iframe.style.opacity = "0";
    iframe.style.pointerEvents = "none";
    iframe.style.border = "0";

    let cleaned = false;
    let fallbackTimer = 0;
    const cleanup = (delayMs = 500) => {
      if (cleaned) return;
      cleaned = true;
      if (fallbackTimer) window.clearTimeout(fallbackTimer);
      window.setTimeout(() => {
        if (iframe.parentNode) iframe.parentNode.removeChild(iframe);
        resolve();
      }, delayMs);
    };

    iframe.onload = () => {
      try {
        const win = iframe.contentWindow;
        if (win) {
          win.addEventListener("afterprint", () => cleanup(250), { once: true });
          const triggerPrint = () => {
            try {
              win.focus();
              win.print();
            } catch {
              cleanup(300);
            }
          };
          const fontsReady = (win.document as Document & { fonts?: { ready: Promise<unknown> } }).fonts?.ready;
          if (fontsReady) {
            fontsReady.then(() => win.requestAnimationFrame(triggerPrint)).catch(() => win.requestAnimationFrame(triggerPrint));
          } else {
            win.requestAnimationFrame(triggerPrint);
          }
          fallbackTimer = window.setTimeout(() => cleanup(0), 60000);
          return;
        }
      } catch {
        // Silently ignore if print dialog blocked by host iframe policy
      }
      cleanup(300);
    };

    document.body.appendChild(iframe);
    iframe.srcdoc = html;
  });
}

function sanitizeExcelSheetName(raw: string): string {
  return raw.replace(/[\\/?*\[\]:]/g, " ").replace(/\s+/g, " ").trim();
}

function getLocalDateStamp(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, "0");
  const d = String(now.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

/**
 * Exports a clean .xlsx containing only the selected rendered form sheets with evaluated values,
 * true column alignment across merged cells, and preserved cell merge ranges.
 */
export function exportSelectedPagesAsXlsx(pages: RenderedFormPage[], fileName: string): void {
  const wb = XLSX.utils.book_new();
  const usedNames = new Set<string>();

  for (const page of pages) {
    const startCol = page.startCol ?? 0;
    const aoa: string[][] = [];
    const merges: XLSX.Range[] = [];

    for (let rIdx = 0; rIdx < page.rows.length; rIdx++) {
      const rowCells = page.rows[rIdx];
      const outRow: string[] = new Array(page.colWidths.length).fill("");
      for (const cell of rowCells) {
        const cOffset = cell.col - startCol;
        if (cOffset < 0) continue;
        while (outRow.length <= cOffset) outRow.push("");
        outRow[cOffset] = cell.text;
        if (cell.colSpan > 1 || cell.rowSpan > 1) {
          merges.push({
            s: { r: rIdx, c: cOffset },
            e: { r: rIdx + Math.max(0, cell.rowSpan - 1), c: cOffset + Math.max(0, cell.colSpan - 1) },
          });
        }
      }
      aoa.push(outRow);
    }

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws["!cols"] = page.colWidths.map((px) => ({ wch: Math.max(2, Math.round(px / 7)) }));
    if (merges.length > 0) ws["!merges"] = merges;

    const cleanRaw = sanitizeExcelSheetName(page.sheetName) || `Sheet_${page.pageNumber}`;
    let baseName = cleanRaw.slice(0, 26);
    if (pages.length > 1) {
      const roleShort = sanitizeExcelSheetName(page.applicantRole).replace(/\s+/g, "").slice(0, 6);
      baseName = `${cleanRaw.slice(0, 20)}_${roleShort}`.slice(0, 28);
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
  a.style.display = "none";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 15000);
}

export function getSuggestedPdfFilename(workbookName: string, recordLabel?: string): string {
  const base = workbookName.replace(/\.xlsx$/i, "").replace(/[^a-zA-Z0-9_-]+/g, "_");
  const who = (recordLabel || "Forms").replace(/[^a-zA-Z0-9_-]+/g, "_").slice(0, 28);
  return `${base}_${who}_${getLocalDateStamp()}.pdf`;
}

export { columnIndexToLetter };
