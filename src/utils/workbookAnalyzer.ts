import JSZip from "jszip";
import * as XLSX from "xlsx";
import type {
  AnalyzedSheetInfo,
  FormSheetSlot,
  ProgressCallback,
  SheetRole,
  SheetTemplate,
  WorkbookColumnInfo,
  WorkbookProfile,
} from "../types";
import { columnIndexToLetter } from "./excelEngine";
import { normalizeForMatching } from "./urduText";

const BANK_FIELD_SYNONYMS: Record<string, string[]> = {
  account_number: [
    "account number", "account no", "acct no", "acc no", "a/c no", "ac no",
    "a/c #", "account #", "acc#", "اکاؤنٹ نمبر",
  ],
  iban: ["iban", "iban no", "iban number", "international bank account"],
  cif_no: [
    "cif", "cif no", "cif number", "customer id", "cust id", "customer no",
    "client id", "سی آئی ایف",
  ],
  title_of_account: [
    "title of account", "account title", "account name", "customer name",
    "client name", "applicant name", "holder name", "full name", "name",
    "name as per cnic", "اکاؤنٹ ٹائٹل", "نام",
  ],
  father_husband_name: [
    "father name", "father/ husband name", "father / husband name", "f/h name",
    "guardian name", "husband name", "s/o", "d/o", "w/o", "والد کا نام",
  ],
  mother_name: ["mother name", "mother's name", "والدہ کا نام"],
  identity_no: [
    "cnic", "cnic no", "cnic number", "nic", "nic no", "id no", "id card",
    "identity no", "identity number", "snic", "national id", "شناختی نمبر",
  ],
  cnic_issue_date: ["cnic issue date", "issue date", "date of issue", "issued on"],
  cnic_expiry_date: ["cnic expiry date", "expiry date", "date of expiry", "valid till", "valid upto"],
  date_of_birth: ["date of birth", "dob", "birth date", "birthday", "تاریخ پیدائش"],
  place_of_birth: ["place of birth", "pob", "birth place"],
  mobile_no: [
    "mobile", "mobile no", "mobile number", "cell", "cell no", "phone",
    "phone no", "contact", "contact no", "tel", "telephone", "موبائل",
  ],
  email_address: ["email", "e-mail", "email address", "mail id", "ای میل"],
  present_address: [
    "present address", "current address", "mailing address", "residential address",
    "correspondence address", "address", "پتہ",
  ],
  present_city: ["present city", "current city", "city", "شہر"],
  permanent_address: ["permanent address", "home address", "مستقل پتہ"],
  permanent_city: ["permanent city"],
  gender: ["gender", "sex", "جنس"],
  religion: ["religion", "مذہب"],
  marital_status: ["marital status", "married", "ازدواجی حیثیت"],
  nationality: ["nationality", "citizenship", "شہریت"],
  residence_status: ["residence status", "residency", "residential status"],
  occupation: ["occupation", "profession", "job", "employment type", "پیشہ"],
  employer_name: ["employer name", "employer", "company", "organization", "department name"],
  employer_group: ["employer group", "sector"],
  consumer_segment: ["consumer segment", "segment", "customer segment"],
  department: ["department", "dept", "محکمہ"],
  designation: ["designation", "rank", "post", "job title", "عہدہ"],
  monthly_income: ["monthly income", "income", "salary", "annual income", "آمدنی"],
  account_type: ["account type", "product", "product name", "type of account", "اکاؤنٹ کی قسم"],
  currency: ["currency", "ccy", "کرنسی"],
  opening_date: ["opening date", "account opening date", "a/c opening date", "date", "تاریخ"],
  customer_type: ["customer type", "client type"],
  zakat_exempted: ["zakat", "zakat exempt", "zakat exempted", "cz-50"],
  purpose_of_account: ["purpose of account", "purpose", "account purpose"],
  source_of_income: ["source of income", "source of funds", "income source"],
  next_of_kin_name: ["next of kin", "nok name", "nominee", "nominee name", "kin name"],
  next_of_kin_cnic: ["next of kin cnic", "nok cnic", "nominee cnic"],
  next_of_kin_relation: ["next of kin relation", "nok relation", "nominee relation", "relationship"],
  next_of_kin_contact: ["next of kin contact", "nok contact", "nok mobile", "nominee mobile"],
  debit_card: ["debit card", "atm card", "card preference", "card type"],
  cheque_book: ["cheque book", "check book", "cheque book required"],
  fatca_status: ["fatca", "fatca status"],
  branch: ["branch", "branch name", "branch code", "br code", "br name", "برانچ"],
  opening_officer: ["opening officer", "account opening officer", "officer", "officer name", "prepared by"],
};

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

function scoreLabelMatch(rawLabel: string, fieldKey: string, fieldLabel: string, anchors: string[]): number {
  const norm = normalizeForMatching(rawLabel)
    .replace(/[:?()\[\]]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!norm || norm.length < 2) return 0;

  const candidates = new Set<string>([
    normalizeForMatching(fieldLabel),
    normalizeForMatching(fieldKey.replace(/_/g, " ")),
    ...anchors.map((a) => normalizeForMatching(a)),
    ...(BANK_FIELD_SYNONYMS[fieldKey] ?? []).map((s) => normalizeForMatching(s)),
  ]);

  let best = 0;
  for (const cand of candidates) {
    if (!cand || cand.length < 2) continue;
    if (norm === cand) return 100;
    if (norm.includes(cand) && cand.length >= 4) {
      best = Math.max(best, 84);
    } else if (cand.includes(norm) && norm.length >= 4) {
      best = Math.max(best, 76);
    } else {
      const aTokens = norm.split(" ").filter((w) => w.length >= 2);
      const bTokens = cand.split(" ").filter((w) => w.length >= 2);
      if (aTokens.length > 0 && bTokens.length > 0) {
        let hits = 0;
        for (const t of aTokens) {
          if (bTokens.includes(t)) hits += 1;
        }
        const ratio = hits / Math.max(aTokens.length, bTokens.length);
        if (hits >= 1 && ratio >= 0.5) {
          best = Math.max(best, Math.round(52 + ratio * 30));
        }
      }
    }
  }
  return best;
}

/**
 * Offline AI matcher: picks the best PDF template field key for a given Excel header or Form Sheet label.
 */
export function suggestFieldKeyForLabel(
  label: string,
  template: SheetTemplate
): { fieldKey: string; confidence: number } {
  let bestKey = "";
  let bestScore = 0;

  for (const field of template.fields) {
    const score = scoreLabelMatch(label, field.key, field.label, field.anchors);
    if (score > bestScore) {
      bestScore = score;
      bestKey = field.key;
    }
  }

  return bestScore >= 60 ? { fieldKey: bestKey, confidence: bestScore } : { fieldKey: "", confidence: 0 };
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

    for (let c = range.s.c; c <= Math.min(range.e.c, 80); c++) {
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

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function formulaReferencesSheet(formula: string, targetSheetName: string): boolean {
  if (!formula || !targetSheetName) return false;
  const escaped = escapeRegExp(targetSheetName);
  const re = new RegExp(`(?:'${escaped}'|${escaped})!`, "i");
  return re.test(formula);
}

function extractMasterColumns(
  ws: XLSX.WorkSheet,
  headerRow: number,
  template: SheetTemplate
): WorkbookColumnInfo[] {
  const ref = ws["!ref"];
  if (!ref) return [];
  const range = XLSX.utils.decode_range(ref);
  const hIdx = headerRow - 1;
  const cols: WorkbookColumnInfo[] = [];

  for (let c = range.s.c; c <= Math.min(range.e.c, 90); c++) {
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

    const suggestion = suggestFieldKeyForLabel(header, template);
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
  masterSheetName: string
): FormSheetSlot[] {
  const ref = ws["!ref"];
  if (!ref) return [];
  const range = XLSX.utils.decode_range(ref);
  const merges = ws["!merges"] ?? [];
  const maxR = Math.min(range.e.r, 120);
  const maxC = Math.min(range.e.c, 26);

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

      const suggestion = suggestFieldKeyForLabel(rawText, template);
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
        const nextMatch = suggestFieldKeyForLabel(currentValue, template);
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

  return slots.slice(0, 60);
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
  onProgress?: ProgressCallback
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
      const cols = extractMasterColumns(ws, headerRow, template);
      const mappedCount = cols.filter((c) => Boolean(c.mappedFieldKey)).length;
      const incoming = incomingLinkCounts.get(sp.name) ?? 0;
      const hasMerges = (ws["!merges"]?.length ?? 0) > 0;
      const lower = sp.name.toLowerCase();

      let score = mappedCount * 5 + Math.min(cols.length, 30) * 1.5 + incoming * 4;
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

    const columns = role === "master" ? extractMasterColumns(ws, headerRow, template) : [];
    const formSlots = role === "form" ? extractFormSlots(ws, template, bestMasterName) : [];

    sheets.push({
      name: sp.name,
      xmlPath: sp.xmlPath,
      role,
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

  const masterSheet = sheets.find((s) => s.name === bestMasterName) || sheets[0];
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
  onProgress?: ProgressCallback
): Promise<WorkbookProfile> {
  const fresh = await analyzeExcelWorkbook(
    profile.fileName,
    buffer,
    template,
    profile.id,
    masterSheetName || profile.masterSheetName,
    onProgress
  );
  return {
    ...fresh,
    uploadedAt: profile.uploadedAt,
    preserveOtherSheets: profile.preserveOtherSheets,
    updateFormDirectSlots: profile.updateFormDirectSlots,
    fillHistory: profile.fillHistory,
  };
}
