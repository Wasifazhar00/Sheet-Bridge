import JSZip from "jszip";
import * as XLSX from "xlsx";
import type {
  AnalyzedSheetInfo,
  CustomSynonymEntry,
  FormEntityRole,
  FormSentenceContext,
  FormSheetContextProfile,
  FormSheetSlot,
  ProgressCallback,
  SheetRole,
  SheetTemplate,
  WorkbookColumnInfo,
  WorkbookProfile,
} from "../types";
import { columnIndexToLetter } from "./excelEngine";
import { analyzeFormSheetContext, extractCellSentenceContext } from "./formContextReader";
import { explainFieldToLabel } from "./semanticBrain";
import { normalizeForMatching } from "./urduText";
import {
  isAccountTitleLabel,
  isOpeningDateLabel,
  isPresentAddressLine1Label,
  isPresentAddressLine2Label,
} from "./validation";

export const CURRENT_WORKBOOK_ANALYZER_VERSION = 10;

export const FIELD_SECTION_ORDER: readonly string[] = [
  "Customer & Personal Info",
  "Account & Bank Details",
  "Remittance & Funds Provider Info",
];

/**
 * Consolidates fine-grained internal labels/tags into 2–3 broad, scannable UI sections
 * (Customer & Personal Info, Account & Bank Details, Remittance & Funds Provider Info)
 * so tables never fragment into tiny 2–3 row blocks.
 */
export function consolidateUiSection(
  rawSection: string,
  fieldKey: string,
  header = ""
): string {
  const rawLow = (rawSection || "").toLowerCase();
  const fk = (fieldKey || "").toLowerCase();
  const h = (header || "").toLowerCase();

  if (
    rawLow.includes("remit") ||
    rawLow.includes("funds provider") ||
    rawLow.includes("provider") ||
    /^(remitter_|remittance_|funds_provider_|funds_from$)/.test(fk) ||
    /\b(remitter|remittance|e[\s-]*remit|sender\s+name|funds?\s*provider|in\s+capacity\s+of|funds?\s+from)\b/.test(
      h
    )
  ) {
    if (/\bsource\s+of\s+funds?\b/.test(h) && !/\bprovider\b/.test(h)) {
      return "Customer & Personal Info";
    }
    return "Remittance & Funds Provider Info";
  }

  if (
    rawLow.includes("account") ||
    rawLow.includes("branch") ||
    rawLow.includes("bank") ||
    rawLow.includes("other") ||
    /(account_type|account_number|title_of_account|mandate|operating_instruction|mode_of_operation|currency|opening_date|cif_no|iban|cheque_book|debit_card|name_on_debit_card|sms_alert|e_statement|purpose_of_account|product|zakat|fatca|pep|crs|branch|opening_officer|verifier|checker|maker|approv)/.test(
      fk
    ) ||
    /\b(account\s*type|assan|asaan|asan|product|scheme|mandate|mode\s*of\s*operation|operating\s*instruction|title\s*of\s*account|account\s*title|account\s*no|a\/?c\s*no|iban|cif|currency|opening\s*date|cheque|debit\s*card|atm|zakat|fatca|pep|purpose|branch|br\.?\s*code|br\.?\s*name|opening\s*officer|bank\s*name)\b/.test(
      h
    )
  ) {
    return "Account & Bank Details";
  }

  return "Customer & Personal Info";
}

/**
 * Returns which consolidated sections should be auto-selected & expanded by default
 * for a given Account Packet Type, keeping secondary entity fields
 * (Remittance & Funds Provider Info) strictly optional/locked on single accounts.
 */
export function getAccountSectionPolicy(
  packetType: string,
  hasRemittanceDataInPdf: boolean,
  hasFundsProviderDataInPdf = false
): { required: Set<string>; optional: Set<string> } {
  const isRemittance = packetType === "remittance";
  const isJointMinor = packetType === "joint-minor-eos";
  const required = new Set<string>([
    "Customer & Personal Info",
    "Account & Bank Details",
  ]);
  const optional = new Set<string>();

  if (
    isRemittance ||
    isJointMinor ||
    hasRemittanceDataInPdf ||
    hasFundsProviderDataInPdf
  ) {
    required.add("Remittance & Funds Provider Info");
  } else {
    optional.add("Remittance & Funds Provider Info");
  }
  return { required, optional };
}

/**
 * Classifies a field key / Excel label into a clean operator-facing section
 * so Excel and PDF columns align inside intuitive, scannable groups.
 */
export function classifyFieldSection(
  fieldKey: string,
  header = "",
  explicitSection = ""
): string {
  const secLow = explicitSection.toLowerCase();
  const fk = (fieldKey || "").toLowerCase();
  const h = (header || "").toLowerCase();

  if (
    secLow.includes("funds provider") ||
    secLow.includes("provider") ||
    /(^funds_provider_|^funds_from$)/.test(fk) ||
    /\b(funds?\s*provider|in\s+capacity\s+of|funds?\s+from)\b/.test(h)
  ) {
    if (/\bsource\s+of\s+funds?\b/.test(h) && !/\bprovider\b/.test(h)) {
      return "Employment & Income";
    }
    return "Funds Provider Info";
  }
  if (
    secLow.includes("remit") ||
    /(remit|remitter|sender|e[\s-]*remit)/.test(fk) ||
    /\b(remitter|remittance|e[\s-]*remit|sender\s+name)\b/.test(h)
  ) {
    return "Remittance Info";
  }
  if (
    secLow.includes("nok") ||
    secLow.includes("kin") ||
    secLow.includes("nominee") ||
    /(next_of_kin|nominee|nok_)/.test(fk) ||
    /\b(next\s*of\s*kin|nominee|nok|waris|emergency\s*contact)\b/.test(h)
  ) {
    return "Next of Kin / Nominee";
  }
  if (
    /(branch|opening_officer|verifier|checker|maker|approv)/.test(fk) ||
    /\b(branch|br\.?\s*code|br\.?\s*name|opening\s*officer|relationship\s*manager|bank\s*name|prepared\s*by|verified\s*by)\b/.test(h)
  ) {
    return "Branch & Officer";
  }
  if (
    /(account_type|account_number|title_of_account|mandate|operating_instruction|mode_of_operation|currency|opening_date|cif_no|iban|cheque_book|debit_card|name_on_debit_card|sms_alert|e_statement|purpose_of_account|product|zakat|fatca|pep|crs)/.test(fk) ||
    /\b(account\s*type|product|scheme|mandate|mode\s*of\s*operation|operating\s*instruction|title\s*of\s*account|account\s*title|account\s*no|a\/?c\s*no|iban|cif|currency|opening\s*date|cheque|debit\s*card|atm|zakat|fatca|pep|purpose)\b/.test(h)
  ) {
    return "Account Details";
  }
  if (
    /(identity_no|cnic|nicop|poc|passport|ntn|tax_id|driving_lic|bform|issue_date|expiry_date)/.test(fk) ||
    /\b(cnic|snic|nicop|passport|identity|id\s*card|issue\s*date|expiry\s*date|valid\s*(till|upto|until)|doi|doe|ntn|tin|tax)\b/.test(h)
  ) {
    return "Identity & CNIC";
  }
  if (
    /(country_of_birth|country_of_residence|nationality|residence_status)/.test(fk) ||
    /\b(country\s+of\s+(birth|residence)|nationality|residence\s+status)\b/.test(h)
  ) {
    return "Personal Information";
  }
  if (
    /(mobile|phone|cell|tel|fax|email|address|city|tehsil|district|province|country|postal|zip)/.test(fk) ||
    /\b(mobile|phone|cell|contact|email|e-mail|address|adress|city|state|tehsil|district|province|postal|zip)\b/.test(h)
  ) {
    return "Contact & Address";
  }
  if (
    /(occupation|employer|business|designation|department|present_department|employee_no|public_servant|income|salary|turnover|source_of|work_|office_|employment|nature_of_business)/.test(fk) ||
    /\b(occupation|profession|employer|business|company|shop|firm|designation|department|dept|posting|employee|cmc|servant|grade|salary|income|turnover|source\s+of\s+(income|funds?)|employment)\b/.test(h)
  ) {
    return "Employment & Income";
  }
  if (
    /(name_as_per_cnic|full_name|customer_name|father|husband|mother|date_of_birth|place_of_birth|gender|marital|religion|nationality|residence_status|education|salutation|applicant)/.test(fk) ||
    /\b(name|father|husband|mother|guardian|birth|dob|pob|gender|sex|marital|religion|nationality|residen|education)\b/.test(h)
  ) {
    return "Personal Information";
  }
  return "Other Info";
}

function cleanExcelEscapes(text: string): string {
  return text
    .replace(/_x000[da]_/gi, " ")
    .replace(/_x0009_/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function decodeXmlEntities(text: string): string {
  return text
    .replace(/_x000[da]_/gi, "\n")
    .replace(/_x0009_/gi, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

const xmlAttrRegexCache = new Map<string, RegExp>();

function getXmlAttr(tag: string, attrName: string): string {
  let re = xmlAttrRegexCache.get(attrName);
  if (!re) {
    re = new RegExp(`\\b${attrName}\\s*=\\s*"([^"]*)"`, "i");
    xmlAttrRegexCache.set(attrName, re);
  }
  const m = tag.match(re);
  return m ? decodeXmlEntities(m[1]) : "";
}

const populatedBoundsCache = new WeakMap<XLSX.WorkSheet, { maxRow: number; maxCol: number }>();
const rowMergesCache = new WeakMap<XLSX.WorkSheet, Map<number, XLSX.Range[]>>();

function getPopulatedBounds(ws: XLSX.WorkSheet): { maxRow: number; maxCol: number } {
  const cached = populatedBoundsCache.get(ws);
  if (cached) return cached;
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
  for (const mg of ws["!merges"] ?? []) {
    if (mg.e.r > maxRow && mg.e.r <= 50000) maxRow = mg.e.r;
    if (mg.e.c > maxCol && mg.e.c <= 16384) maxCol = mg.e.c;
  }
  const res = { maxRow, maxCol };
  populatedBoundsCache.set(ws, res);
  return res;
}

function getRowMergesMap(ws: XLSX.WorkSheet): Map<number, XLSX.Range[]> {
  let map = rowMergesCache.get(ws);
  if (map) return map;
  map = new Map<number, XLSX.Range[]>();
  for (const mg of ws["!merges"] ?? []) {
    if (mg.e.r - mg.s.r > 200) continue;
    for (let r = mg.s.r; r <= mg.e.r; r++) {
      let arr = map.get(r);
      if (!arr) {
        arr = [];
        map.set(r, arr);
      }
      arr.push(mg);
    }
  }
  rowMergesCache.set(ws, map);
  return map;
}

export interface WorksheetMergeSpan {
  startRow: number; // 1-based
  endRow: number;   // 1-based
  startCol: number; // 0-based
  endCol: number;   // 0-based
}

export interface WorksheetMergeIndex {
  spans: WorksheetMergeSpan[];
  getSpan(row1: number, col0: number): WorksheetMergeSpan | null;
}

/**
 * Returns true when a cell contains solely a visual delimiter separating a label from its value cell.
 */
export function isSeparatorOnlyText(raw: string): boolean {
  const s = raw.trim();
  return s.length > 0 && s.length <= 3 && /^[:：=\-–—|]+$/.test(s);
}

/**
 * Parses `<mergeCells>` from raw worksheet XML into a fast row/col lookup index.
 */
export function parseWorksheetMergesFromXml(sheetXml: string): WorksheetMergeIndex {
  const spans: WorksheetMergeSpan[] = [];
  const byRow = new Map<number, WorksheetMergeSpan[]>();
  const mergeRe = /<mergeCell\b[^>]*\bref="([A-Z]+)(\d+):([A-Z]+)(\d+)"[^>]*\/?>/gi;
  let m: RegExpExecArray | null;
  while ((m = mergeRe.exec(sheetXml)) !== null) {
    const startCol = colLettersToIndex(m[1].toUpperCase());
    const startRow = parseInt(m[2], 10);
    const endCol = colLettersToIndex(m[3].toUpperCase());
    const endRow = parseInt(m[4], 10);
    if (endRow - startRow > 250) continue;
    const span: WorksheetMergeSpan = { startRow, endRow, startCol, endCol };
    spans.push(span);
    for (let r = startRow; r <= endRow; r++) {
      let arr = byRow.get(r);
      if (!arr) {
        arr = [];
        byRow.set(r, arr);
      }
      arr.push(span);
    }
  }
  return {
    spans,
    getSpan(row1: number, col0: number): WorksheetMergeSpan | null {
      const list = byRow.get(row1);
      if (!list) return null;
      for (let i = 0; i < list.length; i++) {
        const sp = list[i];
        if (col0 >= sp.startCol && col0 <= sp.endCol) return sp;
      }
      return null;
    },
  };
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
  if (
    isBusinessEntity &&
    fk !== "father_or_company" &&
    (fk === "name_as_per_cnic" ||
      fk === "title_of_account" ||
      fk === "full_name" ||
      fk.includes("father") ||
      fk.includes("husband") ||
      fk.includes("mother"))
  ) {
    score -= 90;
  }
  // Bare "Name" / "Customer Name" / "Applicant Name" / "Full Name" MUST NOT map to Father/Husband/Mother/Kin/Employer/Title fields!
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
    score -= 60; // Never cross-fill Customer Name into Title of Account
  }
  // Exact "Title" / "Account Title" maps cleanly to title_of_account
  if (/(account\s*title|title\s*of|^title$)/.test(low) && fk === "title_of_account") {
    score += 18;
  }
  // Physical / business / residential / line address MUST NOT map to email_address!
  if (/\b(address\s*line|business\s*address|office\s*address|residential\s*address|present\s*address|permanent\s*address|postal\s*address|mailing\s*address|street\s*address)\b/.test(low) && fk.includes("email")) {
    score -= 95;
  }
  // "Address line 2" variants should not collide with primary address, city, or email fields
  if (
    /\baddress\s*line\s*2\b/.test(low) &&
    (fk === "present_address" ||
      fk === "permanent_address" ||
      fk === "business_address" ||
      fk === "employer_address" ||
      fk.includes("city") ||
      fk.includes("email"))
  ) {
    score -= 85;
  }
  // Funds provider / third party / beneficial owner vs primary applicant
  const isFundsProvider =
    /\b(funds?\s*provider|provider|beneficial\s*owner|third\s*party|mandate\s*holder|authorized\s*person|guarantor|introducer|in\s+capacity\s+of|funds?\s+from)\b/.test(low);
  const fkIsProvider = /(provider|beneficial|funds_provider|funds_from|guardian)/.test(fk);
  if (isFundsProvider && !fkIsProvider) {
    score -= 95;
  }
  if (!isFundsProvider && fkIsProvider) {
    if (/^(relation|relationship|rishta)$/.test(low) && fk === "funds_provider_relation") {
      score -= 8;
    } else {
      score -= 90;
    }
  }
  // Never match "funds from" <-> "source of income" / "occupation", nor "undertakings" <-> any data field
  if (/\bfunds?\s+from\b/.test(low) && (fk === "source_of_income" || fk === "occupation")) {
    score -= 95;
  }
  if (/\bsource\s+of\s+(income|funds?)\b/.test(low) && fk === "funds_from") {
    score -= 95;
  }
  if (/\b(undertaking|undertakings|declaration|terms\s+and\s+conditions|disclaimer)\b/.test(low) && !fk.includes("undertaking") && !fk.includes("declaration")) {
    score -= 100;
  }
  // "source of fund" vs "nature of business" / "occupation"
  if (/\bsource\s+of\s+funds?\b/.test(low) && fk === "occupation") {
    score -= 10; // Softly prefer source_of_income / source_of_funds if present
  }
  // "Name of Customer's business" / "Business Name" -> employer_name (NOT occupation / nature of business!)
  const isCustBusinessName =
    /\bname\s+of\s+(the\s+)?(customer'?s?\s+)?(business|company|firm|employer|enterprise|organization)\b|\b(business|company|employer)\s+name\b/.test(low) &&
    !/\bnature\b/.test(low) &&
    !/\baddress|adress|addr\b/.test(low);
  if (isCustBusinessName) {
    if (fk === "employer_name" || fk === "business_name") score += 32;
    if (fk === "occupation" || fk === "business_address" || fk === "employer_address" || fk === "name_as_per_cnic" || fk === "title_of_account") {
      score -= 95;
    }
  }
  // "Nature of Customer's Business" / "Profession / Occupation" -> occupation
  if (/\bnature\s+of\s+(customer'?s?\s+)?business\b/.test(low) || /\bprofession\b.*\boccupation\b|\boccupation\b.*\bprofession\b/.test(low)) {
    if (fk === "occupation") score += 28;
    if (fk === "employer_name" || fk === "business_name" || fk === "name_as_per_cnic" || fk === "title_of_account" || fk === "full_name") {
      score -= 90;
    }
  }
  // Address line 1 / Address line 2 -> present_address_1 / present_address_2
  if (/\baddress\s*line\s*1\b/.test(low) && !/\b(business|permanent|office|employer|branch)\b/.test(low)) {
    if (fk === "present_address_1") score += 28;
  }
  if (/\baddress\s*line\s*2\b/.test(low) && !/\b(business|permanent|office|employer|branch)\b/.test(low)) {
    if (fk === "present_address_2") score += 28;
  }
  // Address line 1 / Address line 2 / Business address / Mailing address vs City / Tehsil / District
  const isFullAddressLabel =
    /\b(address\s*line|business\s*address|residential\s*address|present\s*address|permanent\s*address|postal\s*address|mailing\s*address|office\s*address|adress\b|address\b)/.test(low);
  if (isFullAddressLabel && (fk.includes("city") || fk.includes("tehsil") || fk.includes("district") || fk.includes("province"))) {
    score -= 85;
  }
  const isWorkOrOfficeAddressLabel =
    /\b(business|bus\.?|company|firm|shop|store|office|employer|work|workplace|factory|commercial|branch|bank)\s+(address|adress|addr)\b|\b(address|adress|addr)\s+of\s+(business|bus\.?|company|firm|shop|store|office|employer|work|workplace|factory|commercial|branch|bank)\b/.test(
      low
    );
  const fkIsWorkAddress =
    /(business|bus|company|firm|shop|store|office|employer|work|workplace|factory|commercial|branch).*address/.test(
      fk
    );
  const isHomeOrPermAddressLabel =
    /\b(present|residential|res\.?|current|mailing|correspondence|permanent|perm\.?|home|native)\s+(address|adress|addr)\b|^address$|^adress$/.test(
      low
    );
  if (
    isWorkOrOfficeAddressLabel &&
    !fkIsWorkAddress &&
    (fk === "present_address" ||
      fk === "permanent_address" ||
      fk === "present_city" ||
      fk === "permanent_city" ||
      fk === "email_address" ||
      fk === "employer_name" ||
      fk === "business_name" ||
      fk === "name_of_business" ||
      fk === "branch" ||
      fk === "name_as_per_cnic" ||
      fk === "title_of_account" ||
      fk === "full_name")
  ) {
    score -= 95;
  }
  if (isHomeOrPermAddressLabel && !isWorkOrOfficeAddressLabel && fkIsWorkAddress) {
    score -= 95;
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
  // Issue vs Expiry (including DOI / DOE / Exp / Valid Upto / Validity)
  const isCnicIssueLabel =
    /\b(cnic|snic|nic|id)?\s*(issue|issued|issuance)\b|\bd\.?o\.?i\.?\b/.test(low) &&
    !/\b(expir|exp\b|valid|doe)\b/.test(low);
  const isCnicExpiryLabel =
    /\b(cnic|snic|nic|id)?\s*(expir\w*|exp|valid\s*(?:till|upto|until)|validity)\b|\bd\.?o\.?e\.?\b/.test(low) &&
    !/\b(issue|issued|issuance|doi)\b/.test(low);
  if (isCnicIssueLabel) {
    if (fk === "cnic_issue_date") score += 22;
    if (
      fk.includes("expiry") ||
      fk === "identity_no" ||
      fk === "next_of_kin_cnic" ||
      fk === "name_as_per_cnic" ||
      fk === "title_of_account" ||
      fk === "full_name" ||
      fk === "date_of_birth"
    ) {
      score -= 95;
    }
  }
  if (isCnicExpiryLabel) {
    if (fk === "cnic_expiry_date") score += 22;
    if (
      fk.includes("issue") ||
      fk === "identity_no" ||
      fk === "next_of_kin_cnic" ||
      fk === "name_as_per_cnic" ||
      fk === "title_of_account" ||
      fk === "full_name" ||
      fk === "date_of_birth"
    ) {
      score -= 95;
    }
  }
  // DOB / D.O.B boost and protection against DOI / DOE / POB
  if (/\b(date\s+of\s+birth|d\.?\s*o\.?\s*b\.?|birth\s*date|birthday)\b/.test(low)) {
    if (fk === "date_of_birth") score += 20;
    if (fk === "cnic_issue_date" || fk === "cnic_expiry_date" || fk === "opening_date" || fk === "place_of_birth") {
      score -= 95;
    }
  }
  // Bare "Date" / "Print Date" / "Dated" should NOT map to CNIC Issue Date or Expiry Date
  if (/^(date|dated|print\s*date|form\s*date)$/i.test(low) && (fk.includes("issue") || fk.includes("expiry") || fk === "date_of_birth")) {
    score -= 70;
  }
  // Next of Kin / Nominee vs primary applicant (allow bare "relationship"/"relation" to match next_of_kin_relation)
  const isKin = /(kin|nominee|emergency|waris|nok)/.test(low);
  const fkIsKin = /(kin|nominee|nok)/.test(fk);
  const isBareRelationship = /^(relationship|relation|rishta)$/.test(low);
  if (isBareRelationship) {
    if (fk === "next_of_kin_relation" || fk === "remitter_relationship" || fk.includes("relation")) {
      score += 26;
    } else if (fk === "next_of_kin_name" || fk === "name_as_per_cnic" || fk === "title_of_account" || fk === "remitter_name") {
      score -= 95;
    }
  }
  if (isKin && /\bname\b/.test(low) && (fk === "next_of_kin_relation" || fk === "remitter_relationship")) {
    score -= 95;
  }
  if (isKin && !fkIsKin) score -= 75;
  if (!isKin && fkIsKin && !(isBareRelationship && fk === "next_of_kin_relation")) score -= 75;
  // Mandate of Account / Mode of Operation / Operating Instructions MUST NEVER map to Title of Account, Name, Date, or Account No
  const isMandateLabel = /\b(mandate(\s+of\s+account)?|account\s+mandate|mode\s+of\s+operation|operating\s+instructions?|operation\s+mode)\b/.test(low);
  if (isMandateLabel) {
    if (fk === "mandate_of_account" || fk === "operating_instructions" || fk === "mode_of_operation") {
      score += 26;
    }
    if (
      fk === "title_of_account" ||
      fk === "name_as_per_cnic" ||
      fk === "full_name" ||
      fk === "account_number" ||
      fk === "opening_date" ||
      fk === "designation"
    ) {
      score -= 95;
    }
  }
  // Designation vs Operating Instructions / Account Type / Marital Status
  if (/(operating\s+instructions|mode\s+of\s+operation|mandate|account\s+type|marital\s+status)/.test(low) && fk === "designation") {
    score -= 90;
  }
  // Remittance / e-Remittance must NOT hijack email_address, purpose_of_account, occupation, or customer names
  if (/(e[\s-]*remit|remittance|remitter)/i.test(low) && !/(remit|remittance|remitter)/.test(fk)) {
    score -= 95;
  }
  if (/(nationality|citizenship)/i.test(low) && /(remitter|country)/.test(fk) && fk !== "nationality") {
    score -= 95;
  }
  if (/^(country|sending\s*country)$/i.test(low) && fk === "nationality") {
    score -= 80;
  }
  if (/\bremitter(\s*name)?\b/.test(low) && (fk === "remitter_name" || fk === "excel_remitter_name")) {
    score += 28;
  }
  // Account Title vs Customer Name (and Job Title vs Account Title!)
  if (/(account\s*title|title\s*of|^title$)/.test(low) && fk === "name_as_per_cnic") score -= 65;
  if (/\bjob\s*title\b/.test(low) && (fk === "title_of_account" || fk === "name_as_per_cnic")) score -= 95;
  if (/\bjob\s*title\b/.test(low) && fk === "designation") score += 22;

  // Product / Scheme / Account Type vs Customer Name / Title / Business
  if (/\b(product(\s*name)?|scheme|account\s*type|a\/?c\s*type)\b/.test(low) && (fk === "name_as_per_cnic" || fk === "title_of_account" || fk === "business_name" || fk === "employer_name")) {
    score -= 95;
  }

  // Bank / Branch / Officer / Manager / Verifier vs Customer personal & address fields
  const isBankOrBranchLabel = /\b(bank\s*name|bank\s*address|branch(\s*name|\s*code|\s*address|\s*adress)?|br\.?\s*(code|name))\b/.test(low);
  if (
    isBankOrBranchLabel &&
    (fk === "name_as_per_cnic" ||
      fk === "title_of_account" ||
      fk === "full_name" ||
      fk === "father_husband_name" ||
      fk === "mother_name" ||
      fk === "identity_no" ||
      fk === "present_address" ||
      fk === "permanent_address" ||
      fk === "present_city" ||
      fk === "permanent_city")
  ) {
    score -= 95;
  }
  const isStaffOfficerLabel = /\b(opening\s*officer|account\s*opening\s*officer|relationship\s*manager|branch\s*manager|prepared\s*by|checked\s*by|verified\s*by|approved\s*by|authorized\s*signatory|officer\s*name)\b/.test(low);
  if (
    isStaffOfficerLabel &&
    (fk === "name_as_per_cnic" ||
      fk === "title_of_account" ||
      fk === "full_name" ||
      fk === "father_husband_name" ||
      fk === "mother_name" ||
      fk === "next_of_kin_name")
  ) {
    score -= 95;
  }

  // Country of Birth vs Place of Birth vs Country of Residence vs Nationality vs Residence Status
  const isCountryOfBirthLbl = /\b(country\s+of\s+birth|birth\s*country|country\s+birth)\b/.test(low);
  if (isCountryOfBirthLbl) {
    if (fk === "country_of_birth") score += 32;
    if (fk === "place_of_birth" || fk === "country_of_residence" || fk === "nationality" || fk === "remitter_country" || fk === "present_city") {
      score -= 95;
    }
  }
  const isCountryOfResidenceLbl = /\b(country\s+of\s+residence|residence\s+country|country\s+of\s+stay|residing\s+country)\b/.test(low);
  if (isCountryOfResidenceLbl) {
    if (fk === "country_of_residence") score += 32;
    if (fk === "residence_status" || fk === "nationality" || fk === "country_of_birth" || fk === "remitter_country" || fk === "present_address") {
      score -= 95;
    }
  }
  if (/\bresidence\s+status\b|\bresidential\s+status\b|\bresident\s+status\b/.test(low) && fk === "country_of_residence") {
    score -= 95;
  }

  // Place of Birth vs Date of Birth vs Present City vs CNIC vs Country of Birth
  const isPobLabel = /\b(place\s+of\s+birth|birth\s*place|birth\s*city|pob|city\s+of\s+birth)\b/.test(low);
  if (isPobLabel && (fk === "date_of_birth" || fk === "present_city" || fk === "permanent_city" || fk === "identity_no" || fk === "present_address" || fk === "country_of_birth")) {
    score -= 95;
  }
  if (isPobLabel && fk === "place_of_birth") score += 24;

  // CNIC / Identity No (without issue/expiry/date/name) vs City / Place / Dates / Account# / CIF
  const isBareCnic =
    /\b(cnic|snic|nicop|poc|national\s*id|identity\s*(no|number|card)|id\s*card|shanakhti)\b/.test(low) &&
    !/(issue|issued|issuance|expiry|expired|\bexp\b|valid|validity|date|doi|doe|name|title|copy|status|type|kin|nominee|nok|father|mother|husband|provider|guardian|branch)/.test(low);
  if (
    isBareCnic &&
    (fk === "present_city" ||
      fk === "permanent_city" ||
      fk === "place_of_birth" ||
      fk === "country_of_birth" ||
      fk === "cnic_issue_date" ||
      fk === "cnic_expiry_date" ||
      fk === "date_of_birth" ||
      fk === "opening_date" ||
      fk === "name_as_per_cnic" ||
      fk === "title_of_account" ||
      fk === "account_number" ||
      fk === "cif_no" ||
      fk === "mobile_no" ||
      fk === "email_address")
  ) {
    score -= 95;
  }
  if (isBareCnic && fk === "identity_no") score += 20;

  // City / State / District / Tehsil / Town vs Permanent City / CNIC / Address / Name / Title / POB
  const isCityOnlyLabel =
    /\b(city|state|district|tehsil|town|shehar|distt)\b/.test(low) &&
    !/(address|adress|birth|pob|place\s+of\s+birth|street|house|mohallah|plot|road|sector|branch|bank)/.test(low);
  if (isCityOnlyLabel) {
    if (!/\b(permanent|perm\.?|native)\b/.test(low)) {
      if (fk === "present_city") score += 22;
      if (fk === "permanent_city") score -= 45;
    }
    if (
      fk === "identity_no" ||
      fk === "present_address" ||
      fk === "permanent_address" ||
      fk === "business_address" ||
      fk === "name_as_per_cnic" ||
      fk === "title_of_account" ||
      fk === "place_of_birth" ||
      fk === "country_of_birth" ||
      fk === "account_number" ||
      fk === "mobile_no" ||
      fk === "email_address"
    ) {
      score -= 95;
    }
  }

  // Account Number vs CIF vs CNIC vs Mobile
  if (/\bcif\b/.test(low) && (fk === "account_number" || fk === "identity_no" || fk === "mobile_no")) score -= 85;
  if (/\b(account|acct|acc|a\/?c)\s*(no|num|number|#)\b/.test(low) && (fk === "cif_no" || fk === "identity_no" || fk === "mobile_no")) {
    score -= 85;
  }

  // Govt Service fields: Public Servant BS Grade, CMC / Employee No., Parent Department, Present Dept / Posting
  if (/\b(public\s*servant|bs\s*grade|bps)\b/.test(low)) {
    if (fk === "public_servant_bs_grade") score += 32;
    else score -= 85;
  }
  if (/\b(cmc|employee\s*(no|num|number|#))\b/.test(low)) {
    if (fk === "employee_no") score += 32;
    if (fk === "account_number" || fk === "identity_no" || fk === "cif_no" || fk === "employer_name") score -= 95;
  }
  if (/\bparent\s+department\b/.test(low)) {
    if (fk === "department") score += 28;
    if (fk === "present_department") score -= 75;
  }
  if (/\b(present\s+dept|posting|place\s+of\s+posting)\b/.test(low)) {
    if (fk === "present_department") score += 32;
    if (fk === "department" || fk === "present_address" || fk === "present_city") score -= 85;
  }

  // Income / Salary / Expected Monthly Turnover vs Source of Income / Name / Address
  if (/\b(monthly\s*income|annual\s*income|salary|gross\s*income|turnover)\b/.test(low) && !/source/.test(low)) {
    if (fk === "monthly_income") score += 24;
    if (fk === "source_of_income" || fk === "occupation" || fk === "name_as_per_cnic" || fk === "title_of_account") {
      score -= 85;
    }
  }
  if (/\bsource\s+of\s+(income|funds?)\b/.test(low) && (fk === "monthly_income" || fk === "name_as_per_cnic" || fk === "title_of_account")) {
    score -= 85;
  }

  // Account Type / Product Choosen
  if (/\b(account\s*type|product\s*choosen|product\s*chosen|type\s*of\s*account)\b/.test(low)) {
    if (fk === "account_type") score += 26;
  }

  // Marital Status / Gender / Religion / Nationality / Zakat / FATCA / PEP isolated from Names, Titles, CNIC, Address
  if (/\b(marital\s*status|gender|sex|religion|nationality|zakat|fatca|pep)\b/.test(low) && (fk === "name_as_per_cnic" || fk === "title_of_account" || fk === "identity_no" || fk === "present_address" || fk === "permanent_address" || fk === "present_city")) {
    score -= 95;
  }

  // Account Opening / Date / Status / Category / Mode / Mandate / Type / Title / IBAN / SWIFT MUST NEVER map to account_number
  const isNonAccountNumberLabel =
    /\b(opening|opened|date|dated|status|category|level|mode|mandate|instruction|instructions|operating|type|purpose|currency|ccy|officer|branch|title|iban|swift|bic|ntn|tin|cif)\b/.test(
      low
    ) && !/\b(account|acct|acc|a\/?c)\s*(no|num|number|#)\b/.test(low);
  if (isNonAccountNumberLabel && fk === "account_number") {
    score -= 95;
  }

  // Account Opening Branch -> branch_name / branch (NOT opening_date / opening_officer / branch_code)
  if (/\b(account\s+)?opening\s+branch\b/.test(low)) {
    if (fk === "opening_date" || fk === "opening_officer" || fk === "account_number" || fk === "branch_code" || fk === "title_of_account") score -= 95;
    if (fk === "branch_name") score += 24;
    if (fk === "branch") score += 16;
  }

  // Strict Branch Code vs Branch Name vs Combined Branch separation
  const isBranchCodeLbl =
    /\b(branch|br\.?)\s*(code|cd|no\.?|number|#)\b|\bbr\.?\s*cd\b/.test(low) &&
    !/\b(name|address|adress|addr|iban|swift|bic|title|opening\s*date)\b/.test(low);
  const isBranchNameLbl =
    /\b(branch|br\.?)\s*name\b|\bname\s+of\s+(the\s+)?branch\b/.test(low) &&
    !/\b(code|cd|address|adress|addr|iban|swift|bic|title|opening\s*date|officer|manager)\b/.test(low);
  const isBareBranchLbl =
    /^(branch|برانچ)$/.test(low);
  if (isBranchCodeLbl) {
    if (fk === "branch_code") score += 28;
    if (fk === "branch_name" || fk === "branch" || fk === "title_of_account" || fk === "name_as_per_cnic" || fk === "opening_date" || fk === "account_number" || fk === "cif_no") {
      score -= 95;
    }
  }
  if (isBranchNameLbl) {
    if (fk === "branch_name") score += 28;
    if (fk === "branch_code" || fk === "branch" || fk === "title_of_account" || fk === "name_as_per_cnic" || fk === "opening_date" || fk === "account_number" || fk === "cif_no") {
      score -= 95;
    }
  }
  if (isBareBranchLbl && (fk === "branch_code" || fk === "branch_name")) {
    score -= 40;
  }

  // Strict bidirectional Title of Account vs Account Opening Date / bare Date / Account Number separation
  const isStrictAccountTitleLbl = isAccountTitleLabel(low);
  const isStrictOpeningDateLbl = isOpeningDateLabel(low);
  if (isStrictAccountTitleLbl) {
    if (fk === "title_of_account") score += 24;
    if (
      fk === "opening_date" ||
      fk === "account_number" ||
      fk === "cif_no" ||
      fk === "account_type" ||
      fk === "branch" ||
      fk === "branch_code" ||
      fk === "branch_name" ||
      fk === "date_of_birth" ||
      fk === "cnic_issue_date" ||
      fk === "cnic_expiry_date"
    ) {
      score -= 95;
    }
  }
  if (isStrictOpeningDateLbl) {
    if (fk === "opening_date") score += 26;
    if (
      fk === "title_of_account" ||
      fk === "name_as_per_cnic" ||
      fk === "full_name" ||
      fk === "account_number" ||
      fk === "account_type" ||
      fk === "branch" ||
      fk === "branch_code" ||
      fk === "branch_name" ||
      fk === "opening_officer" ||
      fk === "cif_no"
    ) {
      score -= 95;
    }
  }
  // Bare "Date" / "Dated" / "Print Date" must NEVER map to title_of_account or non-opening dates
  if (/^(date|dated|print\s*date|form\s*date)$/i.test(low)) {
    if (fk === "title_of_account" || fk === "name_as_per_cnic" || fk === "account_number" || fk === "branch_code" || fk === "branch_name") {
      score -= 95;
    }
  }

  // Unrelated date labels & account metadata labels MUST NEVER map to opening_date
  if (
    (/\b(joining|incorporation|registration|established|establishment|expiry|expired|issue|issued|issuance|birth|dob|maturity|renewal|effective|approval|print|posting|transaction)\b/.test(
      low
    ) ||
      /\b(account\s+(category|level|mode|mandate|status|title)|title\s+of\s+(the\s+)?account|operating\s+instructions?)\b/.test(low)) &&
    fk === "opening_date"
  ) {
    score -= 95;
  }

  // IBAN / SWIFT / BIC strictly isolated from account_number, branch, branch_code, branch_name, cif_no, identity_no, mobile_no
  if (
    /\b(iban|international\s+bank\s+account|swift|bic)\b/.test(low) &&
    (fk === "account_number" || fk === "branch" || fk === "branch_code" || fk === "branch_name" || fk === "cif_no" || fk === "identity_no" || fk === "mobile_no")
  ) {
    score -= 95;
  }

  // NTN / TIN / Tax strictly isolated from nationality, names, titles, CNIC, account_number, city
  if (
    /\b(ntn|tin|national\s+tax|tax\s+(no|number|id|status))\b/.test(low) &&
    fk !== "cnic_or_tax_id" &&
    (fk === "nationality" || fk === "name_as_per_cnic" || fk === "title_of_account" || fk === "identity_no" || fk === "account_number" || fk === "present_city")
  ) {
    score -= 95;
  }

  // Relative CNIC ("Father CNIC", "Mother CNIC", "Husband CNIC", "Guardian CNIC") MUST NOT map to customer name/CNIC/dates
  if (
    /\b(father|mother|husband|guardian|walid|walida|shohar)\b/.test(low) &&
    /\b(cnic|nic|snic|id\s*card|identity)\b/.test(low) &&
    !/^(father|mother|husband|guardian)_cnic$/.test(fk)
  ) {
    score -= 95;
  }

  // "Name on Debit Card" / "Name on Card" / "Card Name" -> name_on_debit_card (NOT debit_card or customer name/title)
  if (/\b(name\s+on\s+(debit\s+|atm\s+)?card|card\s+name)\b/.test(low)) {
    if (fk === "name_on_debit_card") score += 25;
    if (fk === "debit_card" || fk === "name_as_per_cnic" || fk === "title_of_account") score -= 95;
  }

  // Branch / Office / Employer / Business / Work Address MUST NOT map to email_address, employer_name, branch/code/name, or present/permanent address
  if (
    /\b(branch|bank|office|employer|business|work|workplace|company|shop|firm)\b/.test(low) &&
    /\b(address|adress|addr)\b/.test(low) &&
    (fk === "email_address" ||
      fk === "employer_name" ||
      fk === "business_name" ||
      fk === "branch" ||
      fk === "branch_code" ||
      fk === "branch_name" ||
      fk === "present_address" ||
      fk === "permanent_address")
  ) {
    score -= 95;
  }

  // Product Type / Scheme MUST NOT map to occupation, opening_date, account_number, names
  if (
    /\b(product(\s+type|\s+name)?|scheme)\b/.test(low) &&
    (fk === "occupation" || fk === "opening_date" || fk === "account_number" || fk === "name_as_per_cnic" || fk === "title_of_account")
  ) {
    score -= 95;
  }

  // Landline / PTCL / Fax isolated from email, CNIC, address
  if (/\b(landline|ptcl|fax)\b/.test(low) && (fk === "email_address" || fk === "identity_no" || fk === "present_address")) {
    score -= 95;
  }

  // Phone number disambiguation: keep Other/Alternate, Residence/Landline, and Office phones separate from primary mobile_no
  const isPhoneWord = /\b(phone|mobile|mob|cell|tel|telephone|contact|number|no)\b/.test(low);
  if (isPhoneWord && /\b(other|alternate|alt|secondary|additional|2nd|second|extra|backup)\b/.test(low)) {
    if (fk === "alternate_mobile_no") score += 30;
    if (fk === "mobile_no" || fk === "residence_phone" || fk === "office_phone") score -= 95;
  } else if (/\bcontact\s*no\.?\s*\(?pakistan\)?/i.test(low)) {
    if (fk === "mobile_no") score += 30;
    if (fk === "alternate_mobile_no" || fk === "country_of_residence" || fk === "nationality") score -= 95;
  }
  if (/\b(residence|residential|res|home|landline|ptcl)\b/.test(low) && /\b(phone|tel|telephone|no|number|contact|landline|ptcl)\b/.test(low)) {
    if (fk === "residence_phone") score += 28;
    if (fk === "mobile_no" || fk === "alternate_mobile_no" || fk === "office_phone") score -= 95;
  }
  if (/\b(office|work|business|off|company|employer)\b/.test(low) && /\b(phone|tel|telephone|mob|mobile|no|number|contact)\b/.test(low)) {
    if (fk === "office_phone") score += 28;
    if (fk === "mobile_no" || fk === "alternate_mobile_no" || fk === "residence_phone") score -= 95;
  }
  if (/\b(remitter|sender)\b/.test(low)) {
    if (/\b(phone|mobile|mob|cell|tel|contact)\b/.test(low)) {
      if (fk === "remitter_contact") score += 35;
      if (fk === "remitter_name" || fk === "mobile_no") score -= 95;
    } else if (/\b(cnic|nic|snic|id)\b/.test(low)) {
      if (fk === "remitter_cnic") score += 35;
      if (fk === "remitter_name" || fk === "identity_no") score -= 95;
    } else if (/\b(address|adress|addr)\b/.test(low)) {
      if (fk === "remitter_address") score += 35;
      if (fk === "remitter_name" || fk === "present_address") score -= 95;
    } else if (/\b(relation|relationship|rishta)\b/.test(low)) {
      if (fk === "remitter_relationship") score += 35;
      if (fk === "remitter_name" || fk === "next_of_kin_relation") score -= 95;
    } else if (/\b(country)\b/.test(low)) {
      if (fk === "remitter_country") score += 35;
      if (fk === "remitter_name" || fk === "nationality") score -= 95;
    }
  }
  if (/\b(funds?\s*provider|provider)\b/.test(low)) {
    if (/\b(cnic|nic|snic|id)\b/.test(low)) {
      if (fk === "funds_provider_cnic") score += 35;
      if (fk === "identity_no" || fk === "remitter_cnic" || fk === "funds_provider_name") score -= 95;
    } else if (/\b(father|husband|walid)\b/.test(low)) {
      if (fk === "funds_provider_father_name") score += 35;
      if (fk === "father_husband_name" || fk === "funds_provider_name") score -= 95;
    } else if (/\b(address|adress|addr)\b/.test(low)) {
      if (fk === "funds_provider_address") score += 35;
      if (fk === "present_address" || fk === "permanent_address" || fk === "undertakings" || fk === "funds_provider_name") score -= 95;
    } else if (/\b(phone|mobile|mob|cell|tel|contact)\b/.test(low)) {
      if (fk === "funds_provider_mobile") score += 35;
      if (fk === "mobile_no" || fk === "funds_provider_name") score -= 95;
    } else if (/\b(capacity)\b/.test(low)) {
      if (fk === "funds_provider_capacity") score += 35;
      if (fk === "funds_provider_name") score -= 95;
    } else if (/\bname\b/.test(low)) {
      if (fk === "funds_provider_name") score += 35;
      if (fk === "name_as_per_cnic" || fk === "title_of_account" || fk === "remitter_name") score -= 95;
    }
  }
  if (/\bfunds?\s+from\b/.test(low)) {
    if (fk === "funds_from") score += 35;
    if (fk === "source_of_income") score -= 95;
  }
  if (/\bsource\s+of\s+(funds?|income)\b/.test(low) && !/\bprovider\b/.test(low)) {
    if (fk === "source_of_income") score += 35;
    if (fk === "funds_from") score -= 95;
  }
  if (/\bin\s+capacity\s+of\b/.test(low)) {
    if (fk === "funds_provider_capacity") score += 35;
    if (fk === "designation" || fk === "occupation") score -= 95;
  }
  if (/\b(address|adress|addr)\b/.test(low) && fk === "undertakings") {
    score -= 95;
  }

  return Math.min(100, score);
}

const EMPTY_CUSTOM_SYNONYMS: CustomSynonymEntry[] = [];
const labelSuggestionCache = new WeakMap<
  SheetTemplate,
  WeakMap<CustomSynonymEntry[], Map<string, { fieldKey: string; confidence: number }>>
>();

/**
 * Unified Offline Semantic AI matcher: picks the best PDF field key for a given
 * Excel header or Form Sheet label using acronyms, custom synonyms, vectors, and anti-swap guards.
 */
export function suggestFieldKeyForLabel(
  label: string,
  template: SheetTemplate,
  customSynonyms: CustomSynonymEntry[] = []
): { fieldKey: string; confidence: number } {
  const cleanLabel = label.replace(/\s+/g, " ").trim();
  if (!cleanLabel || cleanLabel.length < 2) return { fieldKey: "", confidence: 0 };

  const synKey = customSynonyms.length === 0 ? EMPTY_CUSTOM_SYNONYMS : customSynonyms;
  let tplMap = labelSuggestionCache.get(template);
  if (!tplMap) {
    tplMap = new WeakMap();
    labelSuggestionCache.set(template, tplMap);
  }
  let labelMap = tplMap.get(synKey);
  if (!labelMap) {
    labelMap = new Map();
    tplMap.set(synKey, labelMap);
  }
  const cached = labelMap.get(cleanLabel);
  if (cached !== undefined) return cached;

  let bestKey = "";
  let bestScore = 0;

  for (const field of template.fields) {
    const rawScore = scoreLabelMatch(cleanLabel, field.key, field.label, field.anchors, customSynonyms);
    const score = applyAntiSwapPenalty(cleanLabel, field.key, rawScore);
    if (score > bestScore) {
      bestScore = score;
      bestKey = field.key;
    }
  }

  const res = bestScore >= 64 ? { fieldKey: bestKey, confidence: bestScore } : { fieldKey: "", confidence: 0 };
  if (labelMap.size >= 8000) labelMap.clear();
  labelMap.set(cleanLabel, res);
  return res;
}

/**
 * Detects the best header row index (1-based) in a sheet by scanning the top 12 rows
 * for a horizontal strip of concise, unique text headers.
 */
function detectHeaderRow(ws: XLSX.WorkSheet): { headerRow: number; rowCount: number; colCount: number } {
  const ref = ws["!ref"];
  if (!ref) return { headerRow: 1, rowCount: 0, colCount: 0 };
  const range = XLSX.utils.decode_range(ref);
  const pop = getPopulatedBounds(ws);
  const rowCount = Math.max(range.e.r + 1, pop.maxRow + 1);
  const colCount = Math.min(range.e.c + 1, pop.maxCol + 1);

  const scanLimit = Math.min(Math.max(range.e.r, pop.maxRow), 11);
  const colLimit = Math.min(range.e.c, pop.maxCol);
  let bestRow = range.s.r;
  let bestScore = -1;

  for (let r = range.s.r; r <= scanLimit; r++) {
    let textCount = 0;
    let shortUniqueCount = 0;
    const seen = new Set<string>();
    let nonEmptyBelow = 0;

    for (let c = range.s.c; c <= colLimit; c++) {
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
  customSynonyms: CustomSynonymEntry[] = [],
  precomputedHeaderRow?: number
): { isVertical: boolean; columns: WorkbookColumnInfo[]; labelColCount: number } {
  const ref = ws["!ref"];
  if (!ref) return { isVertical: false, columns: [], labelColCount: 0 };
  const range = XLSX.utils.decode_range(ref);
  const pop = getPopulatedBounds(ws);
  const maxR = Math.max(range.e.r, pop.maxRow);
  const maxC = Math.min(Math.max(range.e.c, pop.maxCol), pop.maxCol);

  // First check if the sheet clearly looks like a horizontal multi-row table
  // (>= 5 short unique headers with >= 4 multi-row columns, OR >= 4 distinct field-mapped headers with >= 3 multi-row columns)
  const headerRow = precomputedHeaderRow ?? detectHeaderRow(ws).headerRow;
  const hIdx = headerRow - 1;
  let horizHeaders = 0;
  let horizMappedHeaders = 0;
  let multiRowFilledCols = 0;
  const seenHorizKeys = new Set<string>();
  const horizScanCols = Math.min(range.e.c, pop.maxCol);
  for (let c = range.s.c; c <= horizScanCols; c++) {
    const hCell = ws[XLSX.utils.encode_cell({ r: hIdx, c })];
    const ht = hCell?.v !== undefined && hCell?.v !== null ? String(hCell.v).trim() : "";
    if (!ht || ht.length > 42 || /^\d+$/.test(ht)) continue;
    horizHeaders += 1;
    let belowCount = 0;
    for (let r = hIdx + 1; r <= Math.min(maxR, hIdx + 4); r++) {
      const bc = ws[XLSX.utils.encode_cell({ r, c })];
      if (bc && bc.v !== undefined && String(bc.v).trim() !== "") belowCount += 1;
    }
    if (belowCount >= 2) {
      multiRowFilledCols += 1;
      const mapped = suggestFieldKeyForLabel(ht, template, customSynonyms);
      if (mapped.fieldKey && !seenHorizKeys.has(mapped.fieldKey)) {
        seenHorizKeys.add(mapped.fieldKey);
        horizMappedHeaders += 1;
      }
    }
  }
  if ((horizHeaders >= 5 && multiRowFilledCols >= 4) || (horizMappedHeaders >= 4 && multiRowFilledCols >= 3)) {
    return { isVertical: false, columns: [], labelColCount: 0 };
  }

  // Score populated columns in a single sparse O(populated) pass over ws keys
  const rowMerges = getRowMergesMap(ws);
  const mergeEndCol = (r: number, c: number): number => {
    const list = rowMerges.get(r);
    if (!list) return c;
    for (let i = 0; i < list.length; i++) {
      const mg = list[i];
      if (c >= mg.s.c && c <= mg.e.c) return mg.e.c;
    }
    return c;
  };

  interface CandidateColStats {
    col: number;
    labelRows: number;
    mappedRows: number;
    distinctLabels: Set<string>;
    distinctMapped: Set<string>;
    items: WorkbookColumnInfo[];
  }
  const colStats = new Map<number, CandidateColStats>();

  const HINT_WORD_RE =
    /\b(name|cnic|nic|account|title|address|adress|father|mother|husband|business|bus\.?|workplace|office|source|fund|funds|provider|relation|capacity|branch|mobile|phone|contact|email|dob|d\.o\.b|doi|doe|valid|validity|expir|exp|issue|birth|gender|city|state|district|tehsil|cif|occupation|profession|salary|income|turnover|expected|designation|employer|nominee|kin|religion|marital|nationality|passport|ntn|grade|servant|bs|bps|employee|cmc|posting|dept|department|parent|present|mandate|choosen|chosen|residence|country|product|type)\b/i;

  const isCellLabelLike = (txt: string, suggConf?: number): boolean => {
    if (!txt || txt.length < 2 || txt.length > 64) return false;
    if (/^[\d.,/\-:+\s]+$/.test(txt)) return false;
    if (isSectionDividerText(txt)) return false;
    if (/[:：]\s*$/.test(txt) || HINT_WORD_RE.test(txt)) return true;
    const conf = suggConf ?? suggestFieldKeyForLabel(txt, template, customSynonyms).confidence;
    return conf >= 64;
  };

  interface RawLabelCandidate {
    addr: string;
    r: number;
    c: number;
    endCol: number;
    rawText: string;
    suggestion: { fieldKey: string; confidence: number };
  }
  const rawLabelCandidates: RawLabelCandidate[] = [];
  const labelCountsByCol = new Map<number, Set<string>>();

  for (const addr of Object.keys(ws)) {
    if (addr.startsWith("!")) continue;
    const cell = ws[addr] as XLSX.CellObject | undefined;
    if (!cell || cell.f || cell.v === undefined || cell.v === null) continue;
    const rawText = cleanExcelEscapes(String(cell.w ?? cell.v));
    if (!rawText || rawText.length < 2 || rawText.length > 64) continue;
    if (/^[\d.,/\-:+\s]+$/.test(rawText)) continue;
    if (isSectionDividerText(rawText)) continue;

    const { r, c } = XLSX.utils.decode_cell(addr);
    if (r < range.s.r || r > maxR || c < range.s.c || c > maxC) continue;
    const endCol = mergeEndCol(r, c);
    // Skip full-width merged title banner rows (allow labels merged across 2-3 narrow columns)
    if (endCol - c >= 4) continue;

    const suggestion = suggestFieldKeyForLabel(rawText, template, customSynonyms);
    if (!isCellLabelLike(rawText, suggestion.confidence)) continue;

    rawLabelCandidates.push({ addr, r, c, endCol, rawText, suggestion });
    let set = labelCountsByCol.get(c);
    if (!set) {
      set = new Set<string>();
      labelCountsByCol.set(c, set);
    }
    set.add(rawText.replace(/[:：]\s*$/, "").trim().toLowerCase());
  }

  // Columns with >= 3 distinct stacked labels are independent label blocks (e.g. Col D and Col G on side-by-side sheets).
  // Never let a left label column's blank-row scan jump across empty columns into another label block!
  const stackedLabelCols = new Set<number>();
  for (const [colIdx, lblSet] of labelCountsByCol.entries()) {
    if (lblSet.size >= 3) {
      stackedLabelCols.add(colIdx);
    }
  }

  for (const cand of rawLabelCandidates) {
    const { addr, r, c, endCol, rawText, suggestion } = cand;
    let valueCol = endCol + 1;
    if (valueCol > maxC + 4) continue;
    let valueAddr = XLSX.utils.encode_cell({ r, c: valueCol });
    let valCell = ws[valueAddr] as XLSX.CellObject | undefined;
    let valText =
      valCell && !valCell.f && valCell.v !== undefined && valCell.v !== null
        ? cleanExcelEscapes(String(valCell.w ?? valCell.v))
        : "";

    // Scan right across pure separator cells (":", "=", "-") or blank spacer columns (up to +5 cols)
    // to find the actual value slot for wide/formatted vertical Data sheets (e.g. A1:C1 merged, D1 blank, E1 value),
    // while strictly stopping BEFORE entering any independent stacked label column (such as Col D -> E -> blank F -> Col G).
    if (!valCell?.f && (valText === "" || isSeparatorOnlyText(valText))) {
      for (let step = 1; step <= 5; step++) {
        const candCol = endCol + step;
        if (candCol > maxC + 4) break;
        if (step > 1 && stackedLabelCols.has(candCol)) {
          break;
        }
        const candAddr = XLSX.utils.encode_cell({ r, c: candCol });
        const candCell = ws[candAddr] as XLSX.CellObject | undefined;
        const candTxt =
          candCell && !candCell.f && candCell.v !== undefined && candCell.v !== null
            ? cleanExcelEscapes(String(candCell.w ?? candCell.v))
            : "";
        if (!candCell?.f && (candTxt === "" || isSeparatorOnlyText(candTxt))) {
          continue;
        }
        const afterSeparator = step > 1 && isSeparatorOnlyText(valText);
        const rightNeighbor = ws[XLSX.utils.encode_cell({ r, c: candCol + 1 })] as XLSX.CellObject | undefined;
        const rightNeighborHasVal = Boolean(
          rightNeighbor &&
            (rightNeighbor.f ||
              (rightNeighbor.v !== undefined &&
                rightNeighbor.v !== null &&
                String(rightNeighbor.v).trim() !== ""))
        );
        const candLooksLikeSeparateLabel =
          !afterSeparator &&
          Boolean(candTxt) &&
          (isSectionDividerText(candTxt) ||
            /[:：]\s*$/.test(candTxt) ||
            (step > 1 && isCellLabelLike(candTxt)) ||
            (rightNeighborHasVal &&
              suggestFieldKeyForLabel(candTxt, template, customSynonyms).confidence >= 84));
        if (!candLooksLikeSeparateLabel) {
          valueCol = candCol;
          valueAddr = candAddr;
          valCell = candCell;
          valText = candTxt;
        }
        break;
      }
    }

    const isFormulaVal = Boolean(valCell?.f);

    // Value cell should NOT look like a trailing-colon label or separator
    if (valText && (/[:：]\s*$/.test(valText) || isSeparatorOnlyText(valText))) continue;

    if (!isFormulaVal && valText && valText.length >= 2 && valText.length <= 42) {
      const valAsLabel = suggestFieldKeyForLabel(valText, template, customSynonyms);
      const nextRightCell = ws[XLSX.utils.encode_cell({ r, c: valueCol + 1 })] as XLSX.CellObject | undefined;
      const nextRightHasVal = Boolean(
        nextRightCell &&
          (nextRightCell.f || (nextRightCell.v !== undefined && nextRightCell.v !== null && String(nextRightCell.v).trim() !== ""))
      );
      if (
        valAsLabel.fieldKey &&
        valAsLabel.fieldKey !== suggestion.fieldKey &&
        valAsLabel.confidence >= 84 &&
        nextRightHasVal
      ) {
        continue;
      }
    }

    let stats = colStats.get(c);
    if (!stats) {
      stats = {
        col: c,
        labelRows: 0,
        mappedRows: 0,
        distinctLabels: new Set<string>(),
        distinctMapped: new Set<string>(),
        items: [],
      };
      colStats.set(c, stats);
    }
    const cleanHeader = rawText.replace(/[:：]\s*$/, "").trim();
    stats.labelRows += 1;
    stats.distinctLabels.add(cleanHeader.toLowerCase());
    if (suggestion.fieldKey) {
      stats.mappedRows += 1;
      stats.distinctMapped.add(suggestion.fieldKey);
    }

    stats.items.push({
      index: c,
      letter: columnIndexToLetter(valueCol),
      header: cleanHeader,
      sampleValues: valText ? [valText] : [],
      mappedFieldKey: suggestion.fieldKey,
      isFormulaColumn: isFormulaVal,
      confidence: suggestion.confidence,
      labelCellAddress: addr.toUpperCase(),
      valueCellAddress: valueAddr,
      rowNumber: r + 1,
      valueColIndex: valueCol,
    });
  }

  // Align blank rows within each vertical label column to its dominant value column
  // (e.g. if populated rows in Col A write to Col E, blank rows in Col A also target Col E instead of blank spacer Col B)
  for (const cand of colStats.values()) {
    const valColCounts = new Map<number, number>();
    for (const it of cand.items) {
      if ((it.sampleValues && it.sampleValues.length > 0) || it.isFormulaColumn) {
        if (typeof it.valueColIndex === "number") {
          valColCounts.set(it.valueColIndex, (valColCounts.get(it.valueColIndex) ?? 0) + 1);
        }
      }
    }
    let domValCol = -1;
    let domCount = 0;
    for (const [vc, cnt] of valColCounts.entries()) {
      if (cnt > domCount) {
        domCount = cnt;
        domValCol = vc;
      }
    }
    if (domValCol >= 0 && domCount >= 2) {
      const domLetter = columnIndexToLetter(domValCol);
      for (const it of cand.items) {
        if ((!it.sampleValues || it.sampleValues.length === 0) && !it.isFormulaColumn && typeof it.rowNumber === "number") {
          it.valueColIndex = domValCol;
          it.letter = domLetter;
          it.valueCellAddress = `${domLetter}${it.rowNumber}`;
        }
      }
    }
  }

  const validCols: CandidateColStats[] = [];
  for (const cand of colStats.values()) {
    if (cand.distinctLabels.size >= 3 && cand.distinctMapped.size >= 2) {
      validCols.push(cand);
    }
  }
  if (validCols.length === 0) {
    return { isVertical: false, columns: [], labelColCount: 0 };
  }
  // Include smaller secondary label columns (e.g., 2-row Branch or Nominee block) once primary vertical sheet is confirmed
  for (const cand of colStats.values()) {
    if (validCols.includes(cand)) continue;
    if (cand.distinctLabels.size >= 2 && cand.distinctMapped.size >= 1) {
      validCols.push(cand);
    }
  }

  // Pick dominant label column(s) — e.g. Col D, or a 2-column vertical KV layout (Col A + Col D)
  // Exclude any column that is immediately to the right of a stronger label column (that's the value column!)
  validCols.sort(
    (a, b) =>
      b.distinctMapped.size - a.distinctMapped.size ||
      b.labelRows - a.labelRows ||
      b.mappedRows - a.mappedRows
  );
  const chosenCols: CandidateColStats[] = [];
  const reservedValueCols = new Set<number>();
  for (const cand of validCols) {
    if (reservedValueCols.has(cand.col)) continue;
    if (chosenCols.some((ch) => cand.col === ch.col + 1)) continue;
    chosenCols.push(cand);
    for (const item of cand.items) {
      if (typeof item.valueColIndex === "number") reservedValueCols.add(item.valueColIndex);
    }
    reservedValueCols.add(cand.col + 1);
  }

  const columns = chosenCols.flatMap((ch) => ch.items);
  // Sort by column then row so section context tracking walks cleanly down each vertical label block
  columns.sort((a, b) => a.index - b.index || (a.rowNumber ?? 0) - (b.rowNumber ?? 0));

  let activeCol = -1;
  let prevRow = -1;
  let ctxBlock: "" | "remitter" | "funds_provider" | "nok" = "";
  for (const col of columns) {
    const r = col.rowNumber ?? 0;
    if (col.index !== activeCol || (prevRow > 0 && r - prevRow >= 4)) {
      ctxBlock = "";
      activeCol = col.index;
    }
    prevRow = r;
    const hLow = col.header.replace(/[:：=\s]+$/g, "").trim().toLowerCase();

    if (/\b(funds?\s*provider|in\s+capacity\s+of|funds?\s+from)\b/.test(hLow)) {
      ctxBlock = "funds_provider";
      if (/\b(cnic|nic|snic|id)\b/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_cnic";
        col.confidence = Math.max(col.confidence, 94);
      } else if (/\b(father|husband|walid)\b/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_father_name";
        col.confidence = Math.max(col.confidence, 94);
      } else if (/\b(address|adress|addr)\b/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_address";
        col.confidence = Math.max(col.confidence, 94);
      } else if (/\b(mob|phone|cell|contact|tel)\b/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_mobile";
        col.confidence = Math.max(col.confidence, 94);
      } else if (/\bcapacity\b/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_capacity";
        col.confidence = Math.max(col.confidence, 94);
      } else if (/\bfunds?\s+from\b/.test(hLow)) {
        col.mappedFieldKey = "funds_from";
        col.confidence = Math.max(col.confidence, 94);
      } else if (/\bname\b/.test(hLow) || /funds?\s*provider$/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_name";
        col.confidence = Math.max(col.confidence, 94);
      }
      col.section = "Funds Provider Info";
      continue;
    }
    if (/\b(remitter|remittance|e[\s-]*remit|sender\s+name)\b/.test(hLow)) {
      ctxBlock = "remitter";
      if (/\b(cnic|nic|snic|id)\b/.test(hLow)) {
        col.mappedFieldKey = "remitter_cnic";
        col.confidence = Math.max(col.confidence, 94);
      } else if (/\b(address|adress|addr)\b/.test(hLow)) {
        col.mappedFieldKey = "remitter_address";
        col.confidence = Math.max(col.confidence, 94);
      } else if (/\b(relat|rishta)\b/.test(hLow)) {
        col.mappedFieldKey = "remitter_relationship";
        col.confidence = Math.max(col.confidence, 94);
      } else if (/\bcountry\b/.test(hLow)) {
        col.mappedFieldKey = "remitter_country";
        col.confidence = Math.max(col.confidence, 94);
      } else if (/\b(mob|phone|cell|contact|tel)\b/.test(hLow)) {
        col.mappedFieldKey = "remitter_contact";
        col.confidence = Math.max(col.confidence, 94);
      } else if (/\bname\b/.test(hLow) || /^remitter$/.test(hLow)) {
        col.mappedFieldKey = "remitter_name";
        col.confidence = Math.max(col.confidence, 94);
      }
      col.section = "Remittance Info";
      continue;
    }
    if (/\b(next\s*of\s*kin|nominee|nok|waris)\b/.test(hLow)) {
      ctxBlock = "nok";
      if (/\bname\b/.test(hLow) || /^(next\s*of\s*kin|nominee|nok)$/.test(hLow)) {
        col.mappedFieldKey = "next_of_kin_name";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/\b(cnic|nic|id)\b/.test(hLow)) {
        col.mappedFieldKey = "next_of_kin_cnic";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/\b(relat|rishta)\b/.test(hLow)) {
        col.mappedFieldKey = "next_of_kin_relation";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/\b(mob|phone|cell|contact|tel)\b/.test(hLow)) {
        col.mappedFieldKey = "next_of_kin_contact";
        col.confidence = Math.max(col.confidence, 92);
      }
      col.section = "Next of Kin / Nominee";
      continue;
    }
    // Reset secondary block context on clear primary/account/branch headers
    if (
      /\b(account\s*type|assan|asaan|asan|current\s*account|saving\s*account|product|mandate|title\s*of|customer\s*name|applicant\s*name|branch|cnic\s*issue|cnic\s*expiry|opening\s*date|email|date\s*of\s*birth|occupation|employer|iban|cif|source\s*of\s*(fund|income)|undertaking)\b/.test(hLow)
    ) {
      ctxBlock = "";
    }

    // Apply contextual disambiguation for bare labels inside Remitter, Funds Provider, or Next-of-Kin blocks
    if (ctxBlock === "remitter") {
      if (/^(name|full\s*name)$/.test(hLow)) {
        col.mappedFieldKey = "remitter_name";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/^(cnic|snic|nic|id(\s*no|\s*number|\s*card)?)$/.test(hLow)) {
        col.mappedFieldKey = "remitter_cnic";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/^(address|adress|present\s*address|current\s*address)$/.test(hLow)) {
        col.mappedFieldKey = "remitter_address";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/^(relationship|relation|rishta)$/.test(hLow)) {
        col.mappedFieldKey = "remitter_relationship";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/^(country|sending\s*country)$/.test(hLow)) {
        col.mappedFieldKey = "remitter_country";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/^(mobile|phone|cell|contact|tel)(\s*no|\s*number)?$/.test(hLow)) {
        col.mappedFieldKey = "remitter_contact";
        col.confidence = Math.max(col.confidence, 92);
      }
      col.section = "Remittance Info";
    } else if (ctxBlock === "funds_provider") {
      if (/^(name|full\s*name)$/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_name";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/^(cnic|snic|nic|id(\s*no|\s*number|\s*card)?)$/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_cnic";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/^(father(\s*name)?|husband(\s*name)?)$/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_father_name";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/^(address|adress|present\s*address|current\s*address)$/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_address";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/^(mobile|phone|cell|contact|tel)(\s*no|\s*number)?$/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_mobile";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/^(in\s+capacity\s+of|capacity)$/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_capacity";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/^(relationship|relation|rishta)$/.test(hLow)) {
        col.mappedFieldKey = "funds_provider_relation";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/^funds?\s+from$/.test(hLow)) {
        col.mappedFieldKey = "funds_from";
        col.confidence = Math.max(col.confidence, 92);
      }
      col.section = "Funds Provider Info";
    } else if (ctxBlock === "nok") {
      if (/^(cnic|snic|nic|id(\s*no|\s*number|\s*card)?)$/.test(hLow)) {
        col.mappedFieldKey = "next_of_kin_cnic";
        col.confidence = Math.max(col.confidence, 90);
      } else if (/^(address|adress|present\s*address|current\s*address)$/.test(hLow)) {
        col.mappedFieldKey = "next_of_kin_address";
        col.confidence = Math.max(col.confidence, 90);
      } else if (/^(relationship|relation|rishta)$/.test(hLow)) {
        col.mappedFieldKey = "next_of_kin_relation";
        col.confidence = Math.max(col.confidence, 90);
      } else if (/^(mobile|phone|cell|contact|tel)(\s*no|\s*number)?$/.test(hLow)) {
        col.mappedFieldKey = "next_of_kin_contact";
        col.confidence = Math.max(col.confidence, 90);
      }
      col.section = "Next of Kin / Nominee";
    } else {
      // Disambiguate secondary / other / residence / office phone labels so they never couple with primary mobile_no
      if (/\b(other|alternate|alt|secondary|additional|2nd|second|extra)\b/.test(hLow) && /\b(phone|mobile|mob|cell|tel|contact|no|number)\b/.test(hLow)) {
        col.mappedFieldKey = "alternate_mobile_no";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/\b(residence|residential|res|home|landline|ptcl)\b/.test(hLow) && /\b(phone|tel|telephone|landline|ptcl|no|number|contact)\b/.test(hLow)) {
        col.mappedFieldKey = "residence_phone";
        col.confidence = Math.max(col.confidence, 92);
      } else if (/\b(office|work|business|off|company|employer)\b/.test(hLow) && /\b(phone|tel|telephone|mobile|mob|no|number|contact)\b/.test(hLow)) {
        col.mappedFieldKey = "office_phone";
        col.confidence = Math.max(col.confidence, 92);
      }
      // Fix bare "relationship"/"relation" even when not immediately under a NOK heading
      if (/^(relationship|relation|rishta)$/.test(hLow) && col.mappedFieldKey !== "next_of_kin_relation") {
        col.mappedFieldKey = "next_of_kin_relation";
        col.confidence = Math.max(col.confidence, 88);
      }
      // Fix "Mandate of Account" even if template didn't define a mandate field yet
      if (/\b(mandate(\s+of\s+account)?|account\s+mandate|mode\s+of\s+operation|operating\s+instructions?)\b/.test(hLow)) {
        if (col.mappedFieldKey === "title_of_account" || col.mappedFieldKey === "name_as_per_cnic" || !col.mappedFieldKey) {
          col.mappedFieldKey = "mandate_of_account";
          col.confidence = Math.max(col.confidence, 90);
        }
      }
      // Keep Present Address Line 1 and Address Line 2 cleanly separated even before dynamic template sync
      if (isPresentAddressLine1Label(col.header)) {
        col.mappedFieldKey = "present_address_1";
        col.confidence = 99;
      } else if (isPresentAddressLine2Label(col.header)) {
        col.mappedFieldKey = "present_address_2";
        col.confidence = 99;
      }
      col.section = classifyFieldSection(col.mappedFieldKey, col.header);
    }
  }

  // Keep each vertical label block top-to-bottom (Col D top-to-bottom, then Col G top-to-bottom)
  columns.sort((a, b) => a.index - b.index || (a.rowNumber ?? 0) - (b.rowNumber ?? 0));

  const distinctAll = new Set<string>();
  const distinctMappedAll = new Set<string>();
  for (const col of columns) {
    distinctAll.add(col.header.toLowerCase());
    if (col.mappedFieldKey) distinctMappedAll.add(col.mappedFieldKey);
  }
  const isVertical =
    (distinctAll.size >= 5 && distinctMappedAll.size >= 3) ||
    (multiRowFilledCols < 2 && distinctAll.size >= 3 && distinctMappedAll.size >= 2);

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
  const rowMerges = getRowMergesMap(ws);
  const getCellText = (r: number, c: number): string => {
    if (r < 0 || c < 0) return "";
    let rr = r;
    let cc = c;
    const list = rowMerges.get(r);
    if (list) {
      for (const mg of list) {
        if (c >= mg.s.c && c <= mg.e.c) {
          rr = mg.s.r;
          cc = mg.s.c;
          break;
        }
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
  const pop = getPopulatedBounds(ws);
  const colLimit = Math.min(range.e.c, pop.maxCol);
  const hIdx = headerRow - 1;
  const cols: WorkbookColumnInfo[] = [];

  for (let c = range.s.c; c <= colLimit; c++) {
    const hAddr = XLSX.utils.encode_cell({ r: hIdx, c });
    const hCell = ws[hAddr];
    const header =
      hCell?.v !== undefined && hCell?.v !== null
        ? cleanExcelEscapes(String(hCell.w ?? hCell.v))
        : "";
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
      const val =
        cell.w !== undefined
          ? cleanExcelEscapes(String(cell.w))
          : cell.v !== undefined
          ? cleanExcelEscapes(String(cell.v))
          : "";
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
  const pop = getPopulatedBounds(ws);
  const rowMerges = getRowMergesMap(ws);
  const maxR = Math.min(range.e.r, pop.maxRow);
  const maxC = Math.min(range.e.c, pop.maxCol);

  const findMergeEndCol = (r: number, c: number): number => {
    const list = rowMerges.get(r);
    if (!list) return c;
    for (let i = 0; i < list.length; i++) {
      const m = list[i];
      if (c >= m.s.c && c <= m.e.c) {
        return m.e.c;
      }
    }
    return c;
  };

  const slots: FormSheetSlot[] = [];
  const seenAddr = new Set<string>();

  for (const addr of Object.keys(ws)) {
    if (addr.startsWith("!")) continue;
    const cell = ws[addr] as XLSX.CellObject | undefined;
    if (!cell || cell.f || cell.v === undefined || cell.v === null) continue;
    const rawText = String(cell.v).trim();
    if (!rawText || rawText.length < 2 || rawText.length > 48) continue;
    // Skip numbers/dates/codes acting as values
    if (/^[\d.,/\-:+\s]+$/.test(rawText)) continue;

    const { r, c } = XLSX.utils.decode_cell(addr);
    if (r < range.s.r || r > maxR || c < range.s.c || c > maxC) continue;

    const suggestion = suggestFieldKeyForLabel(rawText, template, customSynonyms);
    if (!suggestion.fieldKey || suggestion.confidence < 72) continue;

    // Target value cell is immediately after the merged span of this label cell (skipping separator-only cell)
    let targetCol = findMergeEndCol(r, c) + 1;
    if (targetCol > maxC + 4) continue;
    let targetAddr = XLSX.utils.encode_cell({ r, c: targetCol });
    let targetCell = ws[targetAddr];
    let currentValue = targetCell?.v !== undefined && targetCell?.v !== null ? String(targetCell.v).trim() : "";
    if (!targetCell?.f && isSeparatorOnlyText(currentValue)) {
      targetCol += 1;
      if (targetCol > maxC + 4) continue;
      targetAddr = XLSX.utils.encode_cell({ r, c: targetCol });
      targetCell = ws[targetAddr];
      currentValue = targetCell?.v !== undefined && targetCell?.v !== null ? String(targetCell.v).trim() : "";
    }
    if (seenAddr.has(targetAddr)) continue;

    const hasFormula = Boolean(targetCell?.f);
    const formula = targetCell?.f ? String(targetCell.f) : undefined;

    // Don't pick another text label or separator as a value cell
    if (!hasFormula && currentValue) {
      if (/[:：]\s*$/.test(currentValue) || isSeparatorOnlyText(currentValue)) continue;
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

  slots.sort((a, b) => a.row - b.row || a.col - b.col);
  return slots;
}

function chooseDefaultMatchColumn(columns: WorkbookColumnInfo[]): string {
  const priority = ["account_number", "identity_no", "cif_no"];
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
    const fCellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/gi;
    let fm: RegExpExecArray | null;
    while ((fm = fCellRe.exec(rawXml)) !== null) {
      if (!fm[2]) continue;
      const refM = fm[1].match(/\br="([A-Z]+\d+)"/i);
      if (!refM) continue;
      const fMatch = fm[2].match(/<f\b[^>]*>([\s\S]*?)<\/f>/i);
      if (fMatch && fMatch[1].trim()) {
        cellFormulaMap.set(refM[1].toUpperCase(), decodeXmlEntities(fMatch[1].trim()));
      }
    }
    formulasBySheet.set(sp.name, cellFormulaMap);

    let totalFormulas = cellFormulaMap.size;
    for (const f of cellFormulaMap.values()) {
      if (!f.includes("!")) continue;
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
          if (!f.includes("!")) continue;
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

  // Memoize per-sheet structural analysis so scoring and final profile assembly never recompute the same sheet twice
  const headerInfoBySheet = new Map<string, ReturnType<typeof detectHeaderRow>>();
  const verticalInfoBySheet = new Map<string, ReturnType<typeof detectVerticalKeyValueSheet>>();
  const horizColsBySheet = new Map<string, WorkbookColumnInfo[]>();

  const getHeaderInfo = (name: string, ws: XLSX.WorkSheet) => {
    let info = headerInfoBySheet.get(name);
    if (!info) {
      info = detectHeaderRow(ws);
      headerInfoBySheet.set(name, info);
    }
    return info;
  };
  const getVerticalInfo = (name: string, ws: XLSX.WorkSheet, headerRow: number) => {
    let info = verticalInfoBySheet.get(name);
    if (!info) {
      info = detectVerticalKeyValueSheet(ws, template, customSynonyms, headerRow);
      verticalInfoBySheet.set(name, info);
    }
    return info;
  };
  const getHorizColumns = (name: string, ws: XLSX.WorkSheet, headerRow: number) => {
    let cols = horizColsBySheet.get(name);
    if (!cols) {
      cols = extractMasterColumns(ws, headerRow, template, customSynonyms);
      horizColsBySheet.set(name, cols);
    }
    return cols;
  };

  // Score sheets to find the Master Data Sheet
  let bestMasterName = forcedMasterSheetName || sheetPaths[0]?.name || "";
  if (!forcedMasterSheetName) {
    let bestMasterScore = -999;
    for (const sp of sheetPaths) {
      const ws = wb.Sheets[sp.name];
      if (!ws) continue;
      const { headerRow, rowCount } = getHeaderInfo(sp.name, ws);
      const verticalCheck = getVerticalInfo(sp.name, ws, headerRow);
      const cols = verticalCheck.isVertical
        ? verticalCheck.columns
        : getHorizColumns(sp.name, ws, headerRow);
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
    const { headerRow, rowCount, colCount } = ws
      ? getHeaderInfo(sp.name, ws)
      : { headerRow: 1, rowCount: 0, colCount: 0 };
    const hasMergedCells = ws ? (ws["!merges"]?.length ?? 0) > 0 : false;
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
      if (!linkedToMaster && ws) {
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
      role === "master" && ws
        ? getVerticalInfo(sp.name, ws, headerRow)
        : { isVertical: false, columns: [], labelColCount: 0 };
    const layoutKind = role === "master" ? (verticalInfo.isVertical ? "vertical-kv" : "horizontal-table") : undefined;
    const columns =
      role === "master" && ws
        ? verticalInfo.isVertical
          ? verticalInfo.columns
          : getHorizColumns(sp.name, ws, headerRow)
        : [];
    const formSlots = role === "form" && ws ? extractFormSlots(ws, template, bestMasterName, customSynonyms) : [];
    const formContext = role === "form" && ws ? analyzeFormSheetContext(sp.name, ws) : undefined;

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
      formContext,
      hasMergedCells,
      hasDrawings,
    });
  }

  // Build quick lookup of read formContext per sheet name so formula tracing understands prose & roles
  const formContextByName = new Map<string, FormSheetContextProfile>();
  for (const s of sheets) {
    if (s.formContext) formContextByName.set(s.name, s.formContext);
  }

  // Trace formula links on every Form sheet back to Master Data sheet cells (vertical KV) AND columns (horizontal tables)
  const tracedLabelsByMasterCol = new Map<number, Set<string>>();
  const formsByMasterCol = new Map<number, Set<string>>();
  const tracedLabelsByMasterCell = new Map<string, Set<string>>();
  const formsByMasterCell = new Map<string, Set<string>>();
  const tracedContextsByMasterCol = new Map<number, FormSentenceContext[]>();
  const tracedContextsByMasterCell = new Map<string, FormSentenceContext[]>();

  const addToMapSet = <K,>(map: Map<K, Set<string>>, key: K, val: string) => {
    let set = map.get(key);
    if (!set) {
      set = new Set<string>();
      map.set(key, set);
    }
    set.add(val);
  };
  const addContextToMap = <K,>(map: Map<K, FormSentenceContext[]>, key: K, ctx: FormSentenceContext) => {
    let list = map.get(key);
    if (!list) {
      list = [];
      map.set(key, list);
    }
    if (list.length >= 6) return;
    if (list.some((x) => x.sheetName === ctx.sheetName && x.sentence === ctx.sentence)) return;
    list.push(ctx);
  };

  for (const sp of sheetPaths) {
    if (sp.name === bestMasterName) continue;
    const ws = wb.Sheets[sp.name];
    if (!ws) continue;
    const sheetCtx = formContextByName.get(sp.name);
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
      // Only trace human form label & sentence context when formula unambiguously points to ONE cell/column
      try {
        const decoded = XLSX.utils.decode_cell(addr);
        const nearbyLabel = findNearbyFormLabel(ws, decoded.r, decoded.c);
        if (nearbyLabel) {
          if (refCells.length === 1) {
            addToMapSet(tracedLabelsByMasterCell, refCells[0], nearbyLabel);
          }
          if (refCols.length === 1) {
            addToMapSet(tracedLabelsByMasterCol, refCols[0], nearbyLabel);
          }
        }
        if (sheetCtx && (refCells.length === 1 || refCols.length === 1)) {
          const sentCtx = extractCellSentenceContext(sp.name, ws, decoded.r, decoded.c, sheetCtx);
          if (sentCtx) {
            sheetCtx.sentenceLinkCount += 1;
            if (refCells.length === 1) {
              addContextToMap(tracedContextsByMasterCell, refCells[0], sentCtx);
            }
            if (refCols.length === 1) {
              addContextToMap(tracedContextsByMasterCol, refCols[0], sentCtx);
            }
          }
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
      if (fMap?.has(key.toUpperCase())) continue;
      const cell = ws[key] as XLSX.CellObject | undefined;
      if (cell?.f) processFormulaCell(key, String(cell.f));
    }
  }

  const pickConsensusRole = (contexts?: FormSentenceContext[]): FormEntityRole | undefined => {
    if (!contexts || contexts.length === 0) return undefined;
    const counts = new Map<FormEntityRole, number>();
    for (const ctx of contexts) {
      counts.set(ctx.expectedRole, (counts.get(ctx.expectedRole) ?? 0) + 1);
    }
    // If all contexts agree on a single non-customer entity role, return it strictly
    const nonCustomer = Array.from(counts.keys()).filter((r) => r !== "customer");
    if (nonCustomer.length === 1 && !counts.has("customer")) {
      return nonCustomer[0];
    }
    let bestRole: FormEntityRole | undefined;
    let bestCount = 0;
    for (const [role, cnt] of counts.entries()) {
      if (cnt > bestCount) {
        bestRole = role;
        bestCount = cnt;
      }
    }
    return bestRole;
  };

  const masterSheet = sheets.find((s) => s.name === bestMasterName) || sheets[0];
  if (masterSheet) {
    const isVert = masterSheet.layoutKind === "vertical-kv";
    masterSheet.columns = masterSheet.columns.map((col) => {
      const cellKey = col.valueCellAddress ? col.valueCellAddress.toUpperCase() : "";
      const traced = isVert && cellKey ? tracedLabelsByMasterCell.get(cellKey) : tracedLabelsByMasterCol.get(col.index);
      const formsSet = isVert && cellKey ? formsByMasterCell.get(cellKey) : formsByMasterCol.get(col.index);
      const contexts = isVert && cellKey ? tracedContextsByMasterCell.get(cellKey) : tracedContextsByMasterCol.get(col.index);
      const labels = traced && traced.size > 0 ? Array.from(traced).slice(0, 8) : col.tracedFormLabels;
      const referencedByForms = formsSet && formsSet.size > 0 ? Array.from(formsSet) : undefined;
      const expectedEntityRole = pickConsensusRole(contexts);

      // ALWAYS inspect linked Form-sheet labels, full prose sentences, AND sheet purposes
      // to intelligently separate Customer vs Funds Provider vs Remitter vs Next of Kin!
      let mappedFieldKey = col.mappedFieldKey;
      let confidence = col.confidence;
      let aiFormCorrected = Boolean(col.aiFormCorrected);
      let inferredSection = col.section;

      const isSectionLockedSecondary =
        ((col.section === "Remittance Info" || col.section === "Remittance / Remitter") &&
          /^(remitter_|remittance_)/.test(mappedFieldKey || "")) ||
        (col.section === "Funds Provider Info" &&
          /^(funds_provider_|funds_from$)/.test(mappedFieldKey || ""));

      // Observe Form sheets consuming this cell using BOTH tab names AND line-by-line prose purpose/sentence roles
      if (!col.isFormulaColumn && !isSectionLockedSecondary && referencedByForms && referencedByForms.length > 0) {
        const allRemit =
          expectedEntityRole === "remitter" ||
          referencedByForms.every((nm) => {
            const fc = formContextByName.get(nm);
            return /(remit|remittance|e[\s-]*remit)/i.test(nm) || fc?.formPurpose === "remittance";
          });
        const allProvider =
          expectedEntityRole === "funds-provider" ||
          referencedByForms.every((nm) => {
            const fc = formContextByName.get(nm);
            return (
              /(funds?\s*provider|provider\s*app|family\s*funds?|unemploy|student|minor|dependent)/i.test(nm) ||
              fc?.formPurpose === "funds-provider"
            );
          });
        const allNok = expectedEntityRole === "nok";
        const hLowRef = col.header.replace(/[:：=\s]+$/g, "").trim().toLowerCase();
        const slotHint = contexts?.[0]?.expectedSlot;

        if (allRemit && !allProvider) {
          inferredSection = "Remittance Info";
          if (/^(name|full\s*name)$/.test(hLowRef) || (slotHint === "name" && !mappedFieldKey)) { mappedFieldKey = "remitter_name"; aiFormCorrected = true; }
          else if (/^(cnic|snic|nic|id(\s*no|\s*number|\s*card)?)$/.test(hLowRef) || (slotHint === "cnic" && !mappedFieldKey)) { mappedFieldKey = "remitter_cnic"; aiFormCorrected = true; }
          else if (/^(address|adress|addr)$/.test(hLowRef) || (slotHint === "address" && !mappedFieldKey)) { mappedFieldKey = "remitter_address"; aiFormCorrected = true; }
          else if (/^(relationship|relation|rishta)$/.test(hLowRef) || (slotHint === "relationship" && !mappedFieldKey)) { mappedFieldKey = "remitter_relationship"; aiFormCorrected = true; }
          else if (/^(country|sending\s*country)$/.test(hLowRef) || (slotHint === "country" && !mappedFieldKey)) { mappedFieldKey = "remitter_country"; aiFormCorrected = true; }
          else if (/^(mobile|phone|cell|contact|tel)(\s*no|\s*number)?$/.test(hLowRef) || (slotHint === "mobile" && !mappedFieldKey)) { mappedFieldKey = "remitter_contact"; aiFormCorrected = true; }
        } else if (allProvider && !allRemit) {
          inferredSection = "Funds Provider Info";
          if (/^(name|full\s*name)$/.test(hLowRef) || (slotHint === "name" && !mappedFieldKey)) { mappedFieldKey = "funds_provider_name"; aiFormCorrected = true; }
          else if (/^(cnic|snic|nic|id(\s*no|\s*number|\s*card)?)$/.test(hLowRef) || (slotHint === "cnic" && !mappedFieldKey)) { mappedFieldKey = "funds_provider_cnic"; aiFormCorrected = true; }
          else if (/^(father(\s*name)?|husband(\s*name)?)$/.test(hLowRef) || (slotHint === "father_name" && !mappedFieldKey)) { mappedFieldKey = "funds_provider_father_name"; aiFormCorrected = true; }
          else if (/^(address|adress|addr)$/.test(hLowRef) || (slotHint === "address" && !mappedFieldKey)) { mappedFieldKey = "funds_provider_address"; aiFormCorrected = true; }
          else if (/^(mobile|phone|cell|contact|tel)(\s*no|\s*number)?$/.test(hLowRef) || (slotHint === "mobile" && !mappedFieldKey)) { mappedFieldKey = "funds_provider_mobile"; aiFormCorrected = true; }
          else if (/^(in\s+capacity\s+of|capacity)$/.test(hLowRef) || (slotHint === "capacity" && !mappedFieldKey)) { mappedFieldKey = "funds_provider_capacity"; aiFormCorrected = true; }
          else if (/^(relationship|relation|rishta)$/.test(hLowRef) || (slotHint === "relationship" && !mappedFieldKey)) { mappedFieldKey = "funds_provider_relation"; aiFormCorrected = true; }
          else if (/^funds?\s+from$/.test(hLowRef) || (slotHint === "funds_from" && !mappedFieldKey)) { mappedFieldKey = "funds_from"; aiFormCorrected = true; }
        } else if (allNok && !mappedFieldKey) {
          if (/^(name|full\s*name)$/.test(hLowRef) || slotHint === "name") { mappedFieldKey = "next_of_kin_name"; aiFormCorrected = true; }
          else if (/^(cnic|snic|nic|id(\s*no|\s*number|\s*card)?)$/.test(hLowRef) || slotHint === "cnic") { mappedFieldKey = "next_of_kin_cnic"; aiFormCorrected = true; }
          else if (/^(relationship|relation|rishta)$/.test(hLowRef) || slotHint === "relationship") { mappedFieldKey = "next_of_kin_relation"; aiFormCorrected = true; }
          else if (/^(mobile|phone|cell|contact|tel)(\s*no|\s*number)?$/.test(hLowRef) || slotHint === "mobile") { mappedFieldKey = "next_of_kin_contact"; aiFormCorrected = true; }
        }
      }

      const stillLocked =
        isSectionLockedSecondary ||
        inferredSection === "Remittance Info" ||
        inferredSection === "Funds Provider Info";

      if (!col.isFormulaColumn && !stillLocked && labels && labels.length > 0) {
        let bestFormKey = "";
        let bestFormScore = 0;
        for (const lbl of labels) {
          const hit = suggestFieldKeyForLabel(lbl, template, customSynonyms);
          if (hit.fieldKey && hit.confidence > bestFormScore) {
            bestFormKey = hit.fieldKey;
            bestFormScore = hit.confidence;
          }
        }
        if (bestFormKey) {
          const currentViolatesAntiSwap =
            Boolean(mappedFieldKey) &&
            applyAntiSwapPenalty(col.header, mappedFieldKey, 100) < 60;
          const formPassesAntiSwap =
            applyAntiSwapPenalty(col.header, bestFormKey, 100) >= 60;
          const shouldOverrideUnmapped = !mappedFieldKey && bestFormScore >= 68;
          const shouldOverrideWeak =
            Boolean(mappedFieldKey) &&
            bestFormKey !== mappedFieldKey &&
            formPassesAntiSwap &&
            (currentViolatesAntiSwap ||
              (bestFormScore >= 84 && confidence < 82) ||
              (bestFormScore >= confidence + 10 && bestFormScore >= 80));

          if (shouldOverrideUnmapped || shouldOverrideWeak) {
            mappedFieldKey = bestFormKey;
            confidence = bestFormScore;
            aiFormCorrected = true;
          }
        }
      }
      const finalSection =
        inferredSection === "Remittance Info" || inferredSection === "Funds Provider Info"
          ? inferredSection
          : !aiFormCorrected && col.section && col.section !== "Other Info" && col.section !== "Other Fields"
          ? col.section
          : classifyFieldSection(mappedFieldKey, col.header);
      return {
        ...col,
        mappedFieldKey,
        confidence,
        section: finalSection,
        aiFormCorrected,
        tracedFormLabels: labels,
        tracedFormContexts: contexts && contexts.length > 0 ? contexts : undefined,
        expectedEntityRole,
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
    analyzerVersion: CURRENT_WORKBOOK_ANALYZER_VERSION,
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
    analyzerVersion: CURRENT_WORKBOOK_ANALYZER_VERSION,
    fillHistory: profile.fillHistory,
  };
}
