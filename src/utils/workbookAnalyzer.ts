import JSZip from "jszip";
import * as XLSX from "xlsx";
import type {
  AnalyzedSheetInfo,
  CustomSynonymEntry,
  FormSheetSlot,
  ProgressCallback,
  SheetRole,
  SheetTemplate,
  WorkbookColumnInfo,
  WorkbookProfile,
} from "../types";
import { columnIndexToLetter } from "./excelEngine";
import { explainFieldToLabel } from "./semanticBrain";
import { normalizeForMatching } from "./urduText";

function decodeXmlEntities(text: string): string {
  return text
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

function getXmlAttr(tag: string, attrName: string): string {
  const re = new RegExp(`\\b${attrName}\\s*=\\s*"([^"]*)"`, "i");
  const m = tag.match(re);
  return m ? decodeXmlEntities(m[1]) : "";
}

/**
 * Extracts exact sheet name -> zip XML path mapping from xl/workbook.xml + xl/_rels/workbook.xml.rels
 */
export async function readWorkbookSheetPaths(zip: JSZip): Promise<{ name: string; xmlPath: string }[]> {
  const wbXml = await zip.file("xl/workbook.xml")?.async("string");
  const relsXml = await zip.file("xl/_rels/workbook.xml.rels")?.async("string");
  if (!wbXml || !relsXml) {
    throw new Error("Invalid .xlsx workbook structure (missing workbook.xml).");
  }

  const relMap = new Map<string, string>();
  const relTagMatches = relsXml.match(/<Relationship\b[^>]*\/?>/gi) ?? [];
  for (const tag of relTagMatches) {
    const id = getXmlAttr(tag, "Id");
    const target = getXmlAttr(tag, "Target").replace(/^\/+/, "");
    if (!id || !target) continue;
    const normalized = target.startsWith("xl/") ? target : `xl/${target.replace(/^\.\//, "")}`;
    relMap.set(id, normalized);
  }

  const sheets: { name: string; xmlPath: string }[] = [];
  const sheetTagMatches = wbXml.match(/<sheet\b[^>]*\/?>/gi) ?? [];
  for (const tag of sheetTagMatches) {
    const name = getXmlAttr(tag, "name");
    const rId = getXmlAttr(tag, "r:id");
    const xmlPath = relMap.get(rId);
    if (name && xmlPath) {
      sheets.push({ name, xmlPath });
    }
  }
  return sheets;
}

/**
 * Checks whether a worksheet references any drawings/images/charts via its .rels file.
 */
async function sheetHasDrawingsOrMedia(zip: JSZip, xmlPath: string): Promise<boolean> {
  const parts = xmlPath.split("/");
  const fileName = parts.pop() || "";
  const relsPath = [...parts, "_rels", `${fileName}.rels`].join("/");
  const relsXml = await zip.file(relsPath)?.async("string");
  if (!relsXml) return false;
  return /drawing|image|chart|oleObject|vmlDrawing/i.test(relsXml);
}

function scoreLabelMatch(
  rawLabel: string,
  fieldKey: string,
  fieldLabel: string,
  anchors: string[],
  customSynonyms: CustomSynonymEntry[] = []
): number {
  const norm = normalizeForMatching(rawLabel)
    .replace(/[:?()\[\]]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!norm || norm.length < 2) return 0;

  return explainFieldToLabel(
    fieldKey,
    fieldLabel,
    anchors,
    rawLabel,
    customSynonyms,
    "balanced"
  ).score;
}

/**
 * Strict anti-swap adjustments shared between Master Sheet detection and surgical filling.
 * Prevents sibling/composite labels (like "Name of Customer's business", "Address line 1",
 * "cnic of Funds Provider", "Operating Instructions") from ever mapping to the wrong field.
 */
export function applyAntiSwapPenalty(rawLabel: string, fieldKey: string, baseScore: number): number {
  const low = rawLabel.replace(/[:：=?\s]+$/g, "").trim().toLowerCase();
  const fk = fieldKey.toLowerCase();
  let score = baseScore;

  // Business / company / shop / employer / firm vs individual customer name, father/mother, or account title
  const isBusinessEntity =
    /\b(business|company|firm|shop|store|enterprise|employer|organization|org|institution|entity)\b/.test(low);
  if (isBusinessEntity && (fk === "name_as_per_cnic" || fk === "title_of_account" || fk.includes("father") || fk.includes("husband") || fk.includes("mother"))) {
    score -= 85;
  }
  // Bare "Name" / "Customer Name" / "Applicant Name" / "Full Name" MUST NOT map to Father/Husband/Mother/Kin/Employer/Type fields!
  const isPrimaryNameLabel =
    /^name$|\b(customer\s*name|applicant\s*name|holder\s*name|name\s*as\s*per\s*cnic|full\s*name)\b/.test(low) &&
    !/(father|husband|mother|kin|nominee|business|company|firm|shop|employer|branch|bank|provider|officer|manager|title)/.test(low);
  if (
    isPrimaryNameLabel &&
    (fk.includes("father") ||
      fk.includes("husband") ||
      fk.includes("mother") ||
      fk.includes("kin") ||
      fk.includes("employer") ||
      fk.includes("business") ||
      fk === "account_type" ||
      fk === "customer_type" ||
      fk === "branch" ||
      fk === "opening_officer" ||
      fk === "department" ||
      fk === "designation")
  ) {
    score -= 95;
  }
  if (isPrimaryNameLabel && (fk === "name_as_per_cnic" || fk === "full_name")) {
    score += 24;
  }
  if (isPrimaryNameLabel && fk === "title_of_account") {
    score -= 10; // Softly prefer name_as_per_cnic / full_name if template has one; otherwise cleanly maps to title_of_account!
  }
  // Exact "Title" / "Account Title" maps cleanly to title_of_account
  if (/(account\s*title|title\s*of|^title$)/.test(low) && fk === "title_of_account") {
    score += 18;
  }
  // Physical / business / residential / line address MUST NOT map to email_address!
  if (/\b(address\s*line|business\s*address|office\s*address|residential\s*address|present\s*address|permanent\s*address|postal\s*address|mailing\s*address|street\s*address)\b/.test(low) && fk.includes("email")) {
    score -= 95;
  }
  // "Address line 2" should not collide with primary present_address (keep line 1 for present_address)
  if (/\baddress\s*line\s*2\b/.test(low) && fk === "present_address") {
    score -= 60;
  }
  // Funds provider / third party / beneficial owner vs primary applicant
  const isFundsProvider =
    /\b(funds?\s*provider|provider|beneficial\s*owner|third\s*party|mandate\s*holder|authorized\s*person|guarantor|introducer)\b/.test(low);
  const fkIsProvider = /(provider|beneficial|funds_provider|guardian)/.test(fk);
  if (isFundsProvider && !fkIsProvider) {
    score -= 85;
  }
  if (!isFundsProvider && fkIsProvider) {
    score -= 75;
  }
  // "source of fund" vs "nature of business" / "occupation"
  if (/\bsource\s+of\s+funds?\b/.test(low) && fk === "occupation") {
    score -= 10; // Softly prefer source_of_income / source_of_funds if present
  }
  if (/\bnature\s+of\s+(customer'?s?\s+)?business\b/.test(low) && (fk === "name_as_per_cnic" || fk === "title_of_account")) {
    score -= 85;
  }
  // Address line 1 / Address line 2 / Business address / Mailing address vs City / Tehsil / District
  const isFullAddressLabel =
    /\b(address\s*line|business\s*address|residential\s*address|present\s*address|permanent\s*address|postal\s*address|mailing\s*address|office\s*address|adress\b|address\b)/.test(low);
  if (isFullAddressLabel && (fk.includes("city") || fk.includes("tehsil") || fk.includes("district") || fk.includes("province"))) {
    score -= 85;
  }
  if (/\bbusiness\s*address|office\s*address|employer\s*address\b/.test(low) && (fk === "present_address" || fk === "permanent_address")) {
    score -= 45;
  }
  // Relation / capacity / "funds from" vs applicant name/status
  if (/\b(in\s+capacity\s+of|funds\s+from|relation|relationship)\b/.test(low) && !/(relation|capacity|funds|source)/.test(fk)) {
    score -= 75;
  }
  // Father/Husband vs Mother
  if (/(father|husband|guardian|walid|shohar)/.test(low) && fk.includes("mother")) score -= 65;
  if (/mother/.test(low) && /(father|husband)/.test(fk)) score -= 65;
  // Present/Current/Mailing vs Permanent
  if (/(present|current|mail)/.test(low) && fk.includes("permanent")) score -= 55;
  if (/permanent/.test(low) && /(present|current|mailing)/.test(fk)) score -= 55;
  // Issue vs Expiry
  if (/issue/.test(low) && fk.includes("expiry")) score -= 65;
  if (/expir/.test(low) && fk.includes("issue")) score -= 65;
  // Bare "Date" / "Print Date" / "Dated" should NOT map to CNIC Issue Date or Expiry Date
  if (/^(date|dated|print\s*date|form\s*date)$/i.test(low) && (fk.includes("issue") || fk.includes("expiry") || fk === "date_of_birth")) {
    score -= 70;
  }
  // Next of Kin / Nominee vs primary applicant
  const isKin = /(kin|nominee|emergency|waris|nok)/.test(low);
  const fkIsKin = /(kin|nominee|nok)/.test(fk);
  if (isKin && !fkIsKin) score -= 75;
  if (!isKin && fkIsKin) score -= 75;
  // Designation vs Operating Instructions / Account Type / Marital Status
  if (/(operating\s+instructions|mode\s+of\s+operation|mandate|account\s+type|marital\s+status)/.test(low) && fk === "designation") {
    score -= 90;
  }
  // Remittance / e-Remittance must NOT hijack email_address, purpose_of_account, occupation, or customer names
  if (/(e[\s-]*remit|remittance|remitter)/i.test(low) && !/(remit|remittance|remitter)/.test(fk)) {
    score -= 95;
  }
  // Account Title vs Customer Name
  if (/(account\s*title|title\s*of|^title$)/.test(low) && fk === "name_as_per_cnic") score -= 60;

  return score;
}

/**
 * Unified Offline Semantic AI matcher: picks the best PDF field key for a given
 * Excel header or Form Sheet label using acronyms, custom synonyms, vectors, and anti-swap guards.
 */
export function suggestFieldKeyForLabel(
  label: string,
  template: SheetTemplate,
  customSynonyms: CustomSynonymEntry[] = []
): { fieldKey: string; confidence: number } {
  let bestKey = "";
  let bestScore = 0;

  for (const field of template.fields) {
    const rawScore = scoreLabelMatch(label, field.key, field.label, field.anchors, customSynonyms);
    const score = applyAntiSwapPenalty(label, field.key, rawScore);
    if (score > bestScore) {
      bestScore = score;
      bestKey = field.key;
    }
  }

  return bestScore >= 64 ? { fieldKey: bestKey, confidence: bestScore } : { fieldKey: "", confidence: 0 };
}

/**
 * Detects the best header row index (1-based) in a sheet by scanning the top 12 rows
 * for a horizontal strip of concise, unique text headers.
 */
function detectHeaderRow(ws: XLSX.WorkSheet): { headerRow: number; rowCount: number; colCount: number } {
  const ref = ws["!ref"];
  if (!ref) return { headerRow: 1, rowCount: 0, colCount: 0 };
  const range = XLSX.utils.decode_range(ref);
  const rowCount = range.e.r + 1;
  const colCount = range.e.c + 1;

  const scanLimit = Math.min(range.e.r, 11);
  let bestRow = range.s.r;
  let bestScore = -1;

  for (let r = range.s.r; r <= scanLimit; r++) {
    let textCount = 0;
    let shortUniqueCount = 0;
    const seen = new Set<string>();
    let nonEmptyBelow = 0;

    for (let c = range.s.c; c <= Math.min(range.e.c, 512); c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      const txt = cell?.v !== undefined && cell?.v !== null ? String(cell.v).trim() : "";
      if (txt) {
        textCount += 1;
        if (txt.length <= 42 && !/^\d+$/.test(txt)) {
          const lower = txt.toLowerCase();
          if (!seen.has(lower)) {
            seen.add(lower);
            shortUniqueCount += 1;
          }
        }
        const belowAddr = XLSX.utils.encode_cell({ r: r + 1, c });
        const belowCell = ws[belowAddr];
        if (belowCell && belowCell.v !== undefined && String(belowCell.v).trim() !== "") {
          nonEmptyBelow += 1;
        }
      }
    }

    const score = shortUniqueCount * 3 + Math.min(nonEmptyBelow, shortUniqueCount) * 1.5 - (textCount === 1 ? 5 : 0);
    if (shortUniqueCount >= 2 && score > bestScore) {
      bestScore = score;
      bestRow = r;
    }
  }

  return { headerRow: bestRow + 1, rowCount, colCount };
}

function isSectionDividerText(text: string): boolean {
  const clean = text.replace(/\s+/g, " ").trim();
  if (!clean || clean.length < 6) return false;
  // E.g. "ADDITIONAL AOF / KYC DETAILS", "CUSTOMER INFORMATION", "SECTION A - PERSONAL DETAILS"
  if (/^[A-Z0-9\s/&\-()]+$/.test(clean) && /\b(DETAILS|INFORMATION|SECTION|PART|HEADER|KYC|AOF|PROVIDER|APPLICANT|BANK\s+USE)\b/.test(clean)) {
    return true;
  }
  return false;
}

/**
 * Detects whether a worksheet uses a vertical "Label | Value" key-value layout
 * (e.g., Col D = field labels like "Title", "Account Number", "Name", "Father Name", "CNIC";
 *  Col E = corresponding values or blank slots), instead of a horizontal multi-record table.
 */
function detectVerticalKeyValueSheet(
  ws: XLSX.WorkSheet,
  template: SheetTemplate,
  customSynonyms: CustomSynonymEntry[] = []
): { isVertical: boolean; columns: WorkbookColumnInfo[]; labelColCount: number } {
  const ref = ws["!ref"];
  if (!ref) return { isVertical: false, columns: [], labelColCount: 0 };
  const range = XLSX.utils.decode_range(ref);
  const maxR = Math.min(range.e.r, 500);
  const maxC = Math.min(range.e.c, 40);

  // First check if the sheet clearly looks like a WIDE horizontal multi-row table
  // (>= 5 short unique headers on a top row AND >= 2 data rows filled underneath across >= 4 cols)
  const { headerRow } = detectHeaderRow(ws);
  const hIdx = headerRow - 1;
  let horizHeaders = 0;
  let multiRowFilledCols = 0;
  for (let c = range.s.c; c <= Math.min(range.e.c, 80); c++) {
    const hCell = ws[XLSX.utils.encode_cell({ r: hIdx, c })];
    const ht = hCell?.v !== undefined && hCell?.v !== null ? String(hCell.v).trim() : "";
    if (!ht || ht.length > 42 || /^\d+$/.test(ht)) continue;
    horizHeaders += 1;
    let belowCount = 0;
    for (let r = hIdx + 1; r <= Math.min(range.e.r, hIdx + 4); r++) {
      const bc = ws[XLSX.utils.encode_cell({ r, c })];
      if (bc && bc.v !== undefined && String(bc.v).trim() !== "") belowCount += 1;
    }
    if (belowCount >= 2) multiRowFilledCols += 1;
  }
  if (horizHeaders >= 5 && multiRowFilledCols >= 4) {
    return { isVertical: false, columns: [], labelColCount: 0 };
  }

  // Score every column as a potential vertical label column
  const merges = ws["!merges"] ?? [];
  const mergeEndCol = (r: number, c: number): number => {
    for (const mg of merges) {
      if (r >= mg.s.r && r <= mg.e.r && c >= mg.s.c && c <= mg.e.c) return mg.e.c;
    }
    return c;
  };
  const isMergedWide = (r: number, c: number): boolean => mergeEndCol(r, c) - c >= 1;

  interface CandidateColStats {
    col: number;
    labelRows: number;
    mappedRows: number;
    items: WorkbookColumnInfo[];
  }
  const colStats = new Map<number, CandidateColStats>();

  for (let c = range.s.c; c <= maxC; c++) {
    let labelRows = 0;
    let mappedRows = 0;
    const items: WorkbookColumnInfo[] = [];

    for (let r = range.s.r; r <= maxR; r++) {
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      if (!cell || cell.f) continue;
      const rawText = String(cell.v ?? "").replace(/\s+/g, " ").trim();
      if (!rawText || rawText.length < 2 || rawText.length > 64) continue;
      if (/^[\d.,/\-:+\s]+$/.test(rawText)) continue;
      if (isSectionDividerText(rawText)) continue;
      // Skip full-width merged title banner rows
      if (isMergedWide(r, c) && mergeEndCol(r, c) - c >= 2) continue;

      const valueCol = mergeEndCol(r, c) + 1;
      if (valueCol > maxC + 2) continue;
      const valCell = ws[XLSX.utils.encode_cell({ r, c: valueCol })];
      const valText =
        valCell && !valCell.f && valCell.v !== undefined && valCell.v !== null
          ? String(valCell.w ?? valCell.v).trim()
          : "";
      const isFormulaVal = Boolean(valCell?.f);

      // Value cell should NOT look like a trailing-colon label of its own
      if (valText && /[:：]\s*$/.test(valText)) continue;

      const suggestion = suggestFieldKeyForLabel(rawText, template, customSynonyms);
      const looksLikeLabel =
        suggestion.confidence >= 64 ||
        /[:：]\s*$/.test(rawText) ||
        /\b(name|cnic|nic|account|title|address|adress|father|mother|husband|business|source|fund|funds|provider|relation|capacity|branch|mobile|phone|email|dob|birth|gender|city|district|tehsil|iban|cif|occupation|salary|income|designation|employer|nominee|kin|religion|marital|nationality|passport|ntn)\b/i.test(
          rawText
        );

      if (!looksLikeLabel) continue;
      labelRows += 1;
      if (suggestion.fieldKey) mappedRows += 1;

      items.push({
        index: c,
        letter: columnIndexToLetter(valueCol),
        header: rawText.replace(/[:：]\s*$/, "").trim(),
        sampleValues: valText ? [valText] : [],
        mappedFieldKey: suggestion.fieldKey,
        isFormulaColumn: isFormulaVal,
        confidence: suggestion.confidence,
        labelCellAddress: XLSX.utils.encode_cell({ r, c }),
        valueCellAddress: XLSX.utils.encode_cell({ r, c: valueCol }),
        rowNumber: r + 1,
        valueColIndex: valueCol,
      });
    }

    if (labelRows >= 4 && mappedRows >= 2) {
      colStats.set(c, { col: c, labelRows, mappedRows, items });
    }
  }

  if (colStats.size === 0) {
    return { isVertical: false, columns: [], labelColCount: 0 };
  }

  // Pick dominant label column(s) — e.g. Col D, or a 2-column vertical KV layout (Col A + Col D)
  // Exclude any column that is immediately to the right of a stronger label column (that's the value column!)
  const sorted = Array.from(colStats.values()).sort((a, b) => b.labelRows - a.labelRows || b.mappedRows - a.mappedRows);
  const chosenCols: CandidateColStats[] = [];
  const reservedValueCols = new Set<number>();
  for (const cand of sorted) {
    if (reservedValueCols.has(cand.col)) continue;
    // Also skip if cand.col is 1 column right of an already-chosen label col
    if (chosenCols.some((ch) => cand.col === ch.col + 1)) continue;
    chosenCols.push(cand);
    reservedValueCols.add(cand.col + 1);
    if (chosenCols.length >= 2) break;
  }

  const columns = chosenCols.flatMap((ch) => ch.items);
  // Sort by row order then column order for clean display
  columns.sort((a, b) => (a.rowNumber ?? 0) - (b.rowNumber ?? 0) || a.index - b.index);

  const totalLabelRows = columns.length;
  const totalMapped = columns.filter((c) => Boolean(c.mappedFieldKey)).length;
  const isVertical = totalLabelRows >= 5 && totalMapped >= 3;

  return {
    isVertical,
    columns: isVertical ? columns : [],
    labelColCount: chosenCols.length,
  };
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function formulaReferencesSheet(formula: string, targetSheetName: string): boolean {
  if (!formula || !targetSheetName) return false;
  const escaped = escapeRegExp(targetSheetName);
  const re = new RegExp(`(?:'${escaped}'|${escaped})!`, "i");
  return re.test(formula);
}

function colLettersToIndex(letters: string): number {
  let idx = 0;
  for (let i = 0; i < letters.length; i++) {
    idx = idx * 26 + (letters.charCodeAt(i) - 64);
  }
  return idx - 1;
}

/**
 * Extracts all Master Sheet column indices referenced by a formula (direct ref, INDEX, or VLOOKUP).
 */
function extractMasterColRefsFromFormula(formula: string, masterSheetName: string): number[] {
  if (!formula || !masterSheetName) return [];
  const escaped = escapeRegExp(masterSheetName);
  const cols = new Set<number>();

  // Direct cell references like Data!D2, 'Master Data'!$AA$3
  const cellRefRe = new RegExp(`(?:'${escaped}'|${escaped})!\\$?([A-Z]+)\\$?\\d+`, "gi");
  let m: RegExpExecArray | null;
  while ((m = cellRefRe.exec(formula)) !== null) {
    cols.add(colLettersToIndex(m[1].toUpperCase()));
  }

  // INDEX(Data!D:D, ...) or INDEX(Data!$D$2:$D$100, ...)
  const indexColRe = new RegExp(
    `INDEX\\s*\\(\\s*(?:'${escaped}'|${escaped})!\\$?([A-Z]+)(?:\\$\\d+)?\\s*:\\s*\\$?[A-Z]+(?:\\$\\d+)?`,
    "gi"
  );
  while ((m = indexColRe.exec(formula)) !== null) {
    cols.add(colLettersToIndex(m[1].toUpperCase()));
  }

  // VLOOKUP(..., Data!A:Z, colNum, ...)
  const vlookupRe = new RegExp(
    `VLOOKUP\\s*\\([^,]+,\\s*(?:'${escaped}'|${escaped})!\\$?([A-Z]+)(?:\\$\\d+)?:\\$?[A-Z]+(?:\\$\\d+)?\\s*,\\s*(\\d+)`,
    "gi"
  );
  while ((m = vlookupRe.exec(formula)) !== null) {
    const startIdx = colLettersToIndex(m[1].toUpperCase());
    const offset = parseInt(m[2], 10) - 1;
    if (Number.isFinite(offset) && offset >= 0) cols.add(startIdx + offset);
  }

  return Array.from(cols);
}

/**
 * Extracts exact Master Sheet cell references (e.g. "E3", "E8") referenced by a formula.
 */
function extractMasterCellRefsFromFormula(formula: string, masterSheetName: string): string[] {
  if (!formula || !masterSheetName) return [];
  const escaped = escapeRegExp(masterSheetName);
  const refs = new Set<string>();
  const cellRefRe = new RegExp(`(?:'${escaped}'|${escaped})!\\$?([A-Z]+)\\$?(\\d+)`, "gi");
  let m: RegExpExecArray | null;
  while ((m = cellRefRe.exec(formula)) !== null) {
    refs.add(`${m[1].toUpperCase()}${m[2]}`);
  }
  return Array.from(refs);
}

/**
 * Finds the nearest concise human label to the left (or directly above) a formula cell on a Form sheet.
 */
function findNearbyFormLabel(ws: XLSX.WorkSheet, row: number, col: number): string {
  const merges = ws["!merges"] ?? [];
  const getCellText = (r: number, c: number): string => {
    if (r < 0 || c < 0) return "";
    let rr = r;
    let cc = c;
    for (const mg of merges) {
      if (r >= mg.s.r && r <= mg.e.r && c >= mg.s.c && c <= mg.e.c) {
        rr = mg.s.r;
        cc = mg.s.c;
        break;
      }
    }
    const cell = ws[XLSX.utils.encode_cell({ r: rr, c: cc })] as XLSX.CellObject | undefined;
    if (!cell || cell.f) return "";
    const raw = cell.w !== undefined ? String(cell.w) : cell.v !== undefined ? String(cell.v) : "";
    return raw.replace(/[:\s]+$/g, "").replace(/\s+/g, " ").trim();
  };

  for (let back = 1; back <= 4; back++) {
    const t = getCellText(row, col - back);
    if (t && t.length >= 2 && t.length <= 52 && !/^[\d.,/\-+\s]+$/.test(t)) {
      return t;
    }
  }
  const above = getCellText(row - 1, col);
  if (above && above.length >= 2 && above.length <= 52 && !/^[\d.,/\-+\s]+$/.test(above)) {
    return above;
  }
  return "";
}

function extractMasterColumns(
  ws: XLSX.WorkSheet,
  headerRow: number,
  template: SheetTemplate,
  customSynonyms: CustomSynonymEntry[] = []
): WorkbookColumnInfo[] {
  const ref = ws["!ref"];
  if (!ref) return [];
  const range = XLSX.utils.decode_range(ref);
  const hIdx = headerRow - 1;
  const cols: WorkbookColumnInfo[] = [];

  for (let c = range.s.c; c <= Math.min(range.e.c, 512); c++) {
    const hAddr = XLSX.utils.encode_cell({ r: hIdx, c });
    const hCell = ws[hAddr];
    const header = hCell?.v !== undefined && hCell?.v !== null ? String(hCell.v).trim() : "";
    if (!header) continue;

    const sampleValues: string[] = [];
    let formulaHits = 0;
    let checkedDataRows = 0;
    for (let r = hIdx + 1; r <= Math.min(range.e.r, hIdx + 8); r++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (!cell) continue;
      checkedDataRows += 1;
      if (cell.f) formulaHits += 1;
      const val = cell.w !== undefined ? String(cell.w).trim() : cell.v !== undefined ? String(cell.v).trim() : "";
      if (val && sampleValues.length < 2) {
        sampleValues.push(val);
      }
    }

    const suggestion = suggestFieldKeyForLabel(header, template, customSynonyms);
    cols.push({
      index: c,
      letter: columnIndexToLetter(c),
      header,
      sampleValues,
      mappedFieldKey: suggestion.fieldKey,
      isFormulaColumn: checkedDataRows > 0 && formulaHits >= Math.ceil(checkedDataRows * 0.6),
      confidence: suggestion.confidence,
    });
  }

  return cols;
}

/**
 * Reads a Form / Print Sheet like a human: looks for short text labels matching
 * known PDF fields and finds the adjacent value cell to its right (respecting merged cells).
 */
function extractFormSlots(
  ws: XLSX.WorkSheet,
  template: SheetTemplate,
  masterSheetName: string,
  customSynonyms: CustomSynonymEntry[] = []
): FormSheetSlot[] {
  const ref = ws["!ref"];
  if (!ref) return [];
  const range = XLSX.utils.decode_range(ref);
  const merges = ws["!merges"] ?? [];
  const maxR = Math.min(range.e.r, 600);
  const maxC = Math.min(range.e.c, 256);

  const findMergeEndCol = (r: number, c: number): number => {
    for (const m of merges) {
      if (r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c) {
        return m.e.c;
      }
    }
    return c;
  };

  const slots: FormSheetSlot[] = [];
  const seenAddr = new Set<string>();

  for (let r = range.s.r; r <= maxR; r++) {
    for (let c = range.s.c; c <= maxC; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (!cell || cell.f) continue;
      const rawText = String(cell.v ?? "").trim();
      if (!rawText || rawText.length < 2 || rawText.length > 48) continue;
      // Skip numbers/dates/codes acting as values
      if (/^[\d.,/\-:+\s]+$/.test(rawText)) continue;

      const suggestion = suggestFieldKeyForLabel(rawText, template, customSynonyms);
      if (!suggestion.fieldKey || suggestion.confidence < 72) continue;

      // Target value cell is immediately after the merged span of this label cell
      const targetCol = findMergeEndCol(r, c) + 1;
      if (targetCol > maxC + 4) continue;
      const targetAddr = XLSX.utils.encode_cell({ r, c: targetCol });
      if (seenAddr.has(targetAddr)) continue;

      const targetCell = ws[targetAddr];
      const hasFormula = Boolean(targetCell?.f);
      const formula = targetCell?.f ? String(targetCell.f) : undefined;
      const currentValue = targetCell?.v !== undefined && targetCell?.v !== null ? String(targetCell.v).trim() : "";

      // Don't pick another text label as a value cell
      if (!hasFormula && currentValue) {
        const nextMatch = suggestFieldKeyForLabel(currentValue, template, customSynonyms);
        if (nextMatch.confidence >= 84 && nextMatch.fieldKey !== suggestion.fieldKey) {
          continue;
        }
      }

      seenAddr.add(targetAddr);
      slots.push({
        cellAddress: targetAddr,
        row: r + 1,
        col: targetCol,
        labelText: rawText,
        currentValue,
        hasFormula,
        formula,
        referencesMaster: Boolean(formula && formulaReferencesSheet(formula, masterSheetName)),
        suggestedFieldKey: suggestion.fieldKey,
        confidence: suggestion.confidence,
        enabled: !hasFormula, // Only enable direct fill on non-formula slots
      });
    }
  }

  return slots;
}

function chooseDefaultMatchColumn(columns: WorkbookColumnInfo[]): string {
  const priority = ["account_number", "iban", "identity_no", "cif_no"];
  for (const key of priority) {
    const col = columns.find((c) => c.mappedFieldKey === key && !c.isFormulaColumn);
    if (col) return col.header;
  }
  const firstMapped = columns.find((c) => c.mappedFieldKey && !c.isFormulaColumn);
  return firstMapped?.header || columns[0]?.header || "";
}

/**
 * Full offline Workbook Study AI: reads a real personal banking .xlsx file,
 * detects its Master Data Sheet vs Form/Print Sheets, checks formulas & drawings,
 * and suggests human-like PDF field mappings for every column and form slot.
 */
const yieldUi = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

export async function analyzeExcelWorkbook(
  fileName: string,
  buffer: ArrayBuffer,
  template: SheetTemplate,
  existingId?: string,
  forcedMasterSheetName?: string,
  onProgress?: ProgressCallback,
  customSynonyms: CustomSynonymEntry[] = []
): Promise<WorkbookProfile> {
  onProgress?.({ percent: 8, detail: `Opening ${fileName}...` });
  await yieldUi();
  const zip = await JSZip.loadAsync(buffer.slice(0));
  const sheetPaths = await readWorkbookSheetPaths(zip);
  onProgress?.({ percent: 18, detail: `Reading ${sheetPaths.length} worksheets...` });
  await yieldUi();

  const wb = XLSX.read(buffer.slice(0), {
    type: "array",
    cellFormula: true,
    cellNF: true,
    sheetStubs: true,
  });

  // Count cross-sheet formula references targeting each sheet name (reading raw XML too so uncached formulas count!)
  const incomingLinkCounts = new Map<string, number>();
  const formulaCountsBySheet = new Map<string, number>();
  const formulasBySheet = new Map<string, Map<string, string>>();

  const totalSheets = Math.max(1, sheetPaths.length);
  for (let i = 0; i < sheetPaths.length; i++) {
    const sp = sheetPaths[i];
    onProgress?.({
      percent: 24 + Math.round(((i + 1) / totalSheets) * 32),
      detail: `Scanning formulas in "${sp.name}" (${i + 1}/${totalSheets})`,
      current: i + 1,
      total: totalSheets,
    });
    await yieldUi();
    const rawXml = (await zip.file(sp.xmlPath)?.async("string")) || "";
    const cellFormulaMap = new Map<string, string>();
    const fCellRe = /<c\b[^>]*\br="([A-Z]+\d+)"[^>]*>([\s\S]*?)<\/c>/gi;
    let fm: RegExpExecArray | null;
    while ((fm = fCellRe.exec(rawXml)) !== null) {
      const fMatch = fm[2].match(/<f\b[^>]*>([\s\S]*?)<\/f>/i);
      if (fMatch && fMatch[1].trim()) {
        cellFormulaMap.set(fm[1].toUpperCase(), decodeXmlEntities(fMatch[1].trim()));
      }
    }
    formulasBySheet.set(sp.name, cellFormulaMap);

    let totalFormulas = cellFormulaMap.size;
    for (const f of cellFormulaMap.values()) {
      for (const other of sheetPaths) {
        if (other.name === sp.name) continue;
        if (formulaReferencesSheet(f, other.name)) {
          incomingLinkCounts.set(other.name, (incomingLinkCounts.get(other.name) ?? 0) + 1);
        }
      }
    }

    const ws = wb.Sheets[sp.name];
    if (ws) {
      for (const key of Object.keys(ws)) {
        if (key.startsWith("!")) continue;
        const cell = ws[key] as XLSX.CellObject | undefined;
        if (cell?.f && !cellFormulaMap.has(key.toUpperCase())) {
          totalFormulas += 1;
          const f = String(cell.f);
          for (const other of sheetPaths) {
            if (other.name === sp.name) continue;
            if (formulaReferencesSheet(f, other.name)) {
              incomingLinkCounts.set(other.name, (incomingLinkCounts.get(other.name) ?? 0) + 1);
            }
          }
        }
      }
    }
    formulaCountsBySheet.set(sp.name, totalFormulas);
  }

  // Score sheets to find the Master Data Sheet
  let bestMasterName = forcedMasterSheetName || sheetPaths[0]?.name || "";
  if (!forcedMasterSheetName) {
    let bestMasterScore = -999;
    for (const sp of sheetPaths) {
      const ws = wb.Sheets[sp.name];
      if (!ws) continue;
      const { headerRow, rowCount } = detectHeaderRow(ws);
      const verticalCheck = detectVerticalKeyValueSheet(ws, template, customSynonyms);
      const cols = verticalCheck.isVertical
        ? verticalCheck.columns
        : extractMasterColumns(ws, headerRow, template, customSynonyms);
      const mappedCount = cols.filter((c) => Boolean(c.mappedFieldKey)).length;
      const incoming = incomingLinkCounts.get(sp.name) ?? 0;
      const hasMerges = (ws["!merges"]?.length ?? 0) > 0;
      const lower = sp.name.toLowerCase();

      let score = mappedCount * 5 + Math.min(cols.length, 30) * 1.5 + incoming * 4;
      if (verticalCheck.isVertical) score += 16;
      if (/master|data|database|register|records|list|customers|accounts/i.test(lower)) score += 18;
      if (/form|print|aof|kyc|ssc|specimen|cheque|slip|card|letter|application|certificate/i.test(lower)) score -= 20;
      if (hasMerges && (ws["!merges"]?.length ?? 0) >= 6) score -= 10;
      if (rowCount >= 2 && cols.length >= 4) score += 6;

      if (score > bestMasterScore) {
        bestMasterScore = score;
        bestMasterName = sp.name;
      }
    }
  }

  const sheets: AnalyzedSheetInfo[] = [];
  for (let i = 0; i < sheetPaths.length; i++) {
    const sp = sheetPaths[i];
    onProgress?.({
      percent: 62 + Math.round(((i + 1) / totalSheets) * 34),
      detail: `Studying layout of "${sp.name}" (${i + 1}/${totalSheets})`,
      current: i + 1,
      total: totalSheets,
    });
    await yieldUi();
    const ws = wb.Sheets[sp.name];
    if (!ws) continue;
    const { headerRow, rowCount, colCount } = detectHeaderRow(ws);
    const hasMergedCells = (ws["!merges"]?.length ?? 0) > 0;
    const hasDrawings = await sheetHasDrawingsOrMedia(zip, sp.xmlPath);
    const formulaCount = formulaCountsBySheet.get(sp.name) ?? 0;

    let linkedToMaster = false;
    if (sp.name !== bestMasterName) {
      const fMap = formulasBySheet.get(sp.name);
      if (fMap) {
        for (const f of fMap.values()) {
          if (formulaReferencesSheet(f, bestMasterName)) {
            linkedToMaster = true;
            break;
          }
        }
      }
      if (!linkedToMaster) {
        for (const key of Object.keys(ws)) {
          if (key.startsWith("!")) continue;
          const cell = ws[key] as XLSX.CellObject | undefined;
          if (cell?.f && formulaReferencesSheet(String(cell.f), bestMasterName)) {
            linkedToMaster = true;
            break;
          }
        }
      }
    }

    const lower = sp.name.toLowerCase();
    let role: SheetRole = "other";
    if (sp.name === bestMasterName) {
      role = "master";
    } else if (
      linkedToMaster ||
      hasDrawings ||
      hasMergedCells ||
      /form|print|aof|kyc|ssc|specimen|cheque|slip|card|letter|application|certificate/i.test(lower)
    ) {
      role = "form";
    }

    const verticalInfo =
      role === "master"
        ? detectVerticalKeyValueSheet(ws, template, customSynonyms)
        : { isVertical: false, columns: [], labelColCount: 0 };
    const layoutKind = role === "master" ? (verticalInfo.isVertical ? "vertical-kv" : "horizontal-table") : undefined;
    const columns =
      role === "master"
        ? verticalInfo.isVertical
          ? verticalInfo.columns
          : extractMasterColumns(ws, headerRow, template, customSynonyms)
        : [];
    const formSlots = role === "form" ? extractFormSlots(ws, template, bestMasterName, customSynonyms) : [];

    sheets.push({
      name: sp.name,
      xmlPath: sp.xmlPath,
      role,
      layoutKind,
      rowCount,
      colCount,
      headerRow,
      columns,
      formulaLinkCount: formulaCount,
      linkedToMaster,
      formSlots,
      hasMergedCells,
      hasDrawings,
    });
  }

  // Trace formula links on every Form sheet back to Master Data sheet cells (vertical KV) AND columns (horizontal tables)
  const tracedLabelsByMasterCol = new Map<number, Set<string>>();
  const formsByMasterCol = new Map<number, Set<string>>();
  const tracedLabelsByMasterCell = new Map<string, Set<string>>();
  const formsByMasterCell = new Map<string, Set<string>>();

  const addToMapSet = <K,>(map: Map<K, Set<string>>, key: K, val: string) => {
    let set = map.get(key);
    if (!set) {
      set = new Set<string>();
      map.set(key, set);
    }
    set.add(val);
  };

  for (const sp of sheetPaths) {
    if (sp.name === bestMasterName) continue;
    const ws = wb.Sheets[sp.name];
    if (!ws) continue;
    const fMap = formulasBySheet.get(sp.name);
    const processFormulaCell = (addr: string, formula: string) => {
      const refCols = extractMasterColRefsFromFormula(formula, bestMasterName);
      const refCells = extractMasterCellRefsFromFormula(formula, bestMasterName);
      for (const colIdx of refCols) {
        addToMapSet(formsByMasterCol, colIdx, sp.name);
      }
      for (const cellRef of refCells) {
        addToMapSet(formsByMasterCell, cellRef, sp.name);
      }
      // Only trace human form label when the formula unambiguously references ONE cell or ONE Master column
      try {
        const decoded = XLSX.utils.decode_cell(addr);
        const nearbyLabel = findNearbyFormLabel(ws, decoded.r, decoded.c);
        if (!nearbyLabel) return;
        if (refCells.length === 1) {
          addToMapSet(tracedLabelsByMasterCell, refCells[0], nearbyLabel);
        }
        if (refCols.length === 1) {
          addToMapSet(tracedLabelsByMasterCol, refCols[0], nearbyLabel);
        }
      } catch {
        // Ignore malformed cell address
      }
    };
    if (fMap) {
      for (const [addr, formula] of fMap.entries()) {
        processFormulaCell(addr, formula);
      }
    }
    for (const key of Object.keys(ws)) {
      if (key.startsWith("!")) continue;
      const cell = ws[key] as XLSX.CellObject | undefined;
      if (cell?.f) processFormulaCell(key, String(cell.f));
    }
  }

  const masterSheet = sheets.find((s) => s.name === bestMasterName) || sheets[0];
  if (masterSheet) {
    const isVert = masterSheet.layoutKind === "vertical-kv";
    masterSheet.columns = masterSheet.columns.map((col) => {
      const cellKey = col.valueCellAddress ? col.valueCellAddress.toUpperCase() : "";
      const traced = isVert && cellKey ? tracedLabelsByMasterCell.get(cellKey) : tracedLabelsByMasterCol.get(col.index);
      const formsSet = isVert && cellKey ? formsByMasterCell.get(cellKey) : formsByMasterCol.get(col.index);
      const labels = traced && traced.size > 0 ? Array.from(traced).slice(0, 8) : col.tracedFormLabels;
      const referencedByForms = formsSet && formsSet.size > 0 ? Array.from(formsSet) : undefined;

      // If header was cryptic (unmapped), re-match using traced form labels!
      let mappedFieldKey = col.mappedFieldKey;
      let confidence = col.confidence;
      if (!mappedFieldKey && !col.isFormulaColumn && labels && labels.length > 0) {
        for (const lbl of labels) {
          const hit = suggestFieldKeyForLabel(lbl, template, customSynonyms);
          if (hit.fieldKey && hit.confidence > confidence) {
            mappedFieldKey = hit.fieldKey;
            confidence = hit.confidence;
          }
        }
      }
      return {
        ...col,
        mappedFieldKey,
        confidence,
        tracedFormLabels: labels,
        referencedByForms,
      };
    });
  }
  const now = new Date().toISOString();

  onProgress?.({ percent: 100, detail: `Workbook "${fileName}" ready` });

  return {
    id: existingId || `wb-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
    fileName,
    fileSize: buffer.byteLength,
    uploadedAt: now,
    lastUpdatedAt: now,
    masterSheetName: masterSheet?.name || "",
    headerRow: masterSheet?.headerRow || 1,
    matchKeyColumn: chooseDefaultMatchColumn(masterSheet?.columns || []),
    preserveOtherSheets: true,
    updateFormDirectSlots: false,
    sheets,
    fillHistory: [],
  };
}

/**
 * Re-studies a workbook profile against a chosen Master Sheet name or template without losing the saved file.
 */
export async function reanalyzeWorkbookWithOptions(
  profile: WorkbookProfile,
  buffer: ArrayBuffer,
  template: SheetTemplate,
  masterSheetName?: string,
  onProgress?: ProgressCallback,
  customSynonyms: CustomSynonymEntry[] = []
): Promise<WorkbookProfile> {
  const fresh = await analyzeExcelWorkbook(
    profile.fileName,
    buffer,
    template,
    profile.id,
    masterSheetName || profile.masterSheetName,
    onProgress,
    customSynonyms
  );
  return {
    ...fresh,
    uploadedAt: profile.uploadedAt,
    preserveOtherSheets: profile.preserveOtherSheets,
    updateFormDirectSlots: profile.updateFormDirectSlots,
    fillHistory: profile.fillHistory,
  };
}
