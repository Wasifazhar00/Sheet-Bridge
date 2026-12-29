import type {
  AiAuditFinding,
  BrainAuditMemory,
  BrainBlockedMapping,
  WorkbookAuditFinding,
  WorkbookAuditResult,
  WorkbookProfile,
} from "../types";
import {
  ACCOUNT_PACKET_LABELS,
  detectAccountPacketType,
  detectProviderIsBusiness,
  type AccountPacketType,
} from "./accountPacketRules";
import { classifyApplicantStatus } from "./formContextReader";
import { reasonLikeHumanBankOfficer } from "./humanReasoningMind";
import { classifyValueEntity } from "./semanticBrain";
import { normalizeForMatching } from "./urduText";
import {
  hasCombinedBranchCodeAndName,
  isPureBranchCode,
  parseFlexibleDate,
  splitBranchCodeAndName,
} from "./validation";
import type { CellWriteAudit } from "./workbookSurgicalFill";

const BRAIN_MEMORY_KEY = "sheetbridge_brain_memory_v1";

export type BankingValueRole =
  | "business"
  | "person"
  | "city"
  | "status"
  | "category"
  | "cnic"
  | "mobile"
  | "email"
  | "date"
  | "address"
  | "numeric"
  | "unknown";

export interface ClassifiedBankingValue {
  role: BankingValueRole;
  confidence: number;
  cue?: string;
}

function normText(raw: string): string {
  return normalizeForMatching(raw)
    .toLowerCase()
    .replace(/[\s\u00A0]+/g, " ")
    .trim();
}

function normHeader(raw: string): string {
  return normText(raw)
    .replace(/[:?()\[\]{}/\\.,;_-]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

// ---------- Persistent Offline Context-Learning Memory ----------

export function loadBrainMemory(): BrainAuditMemory {
  try {
    const raw = localStorage.getItem(BRAIN_MEMORY_KEY);
    if (!raw) return { blockedMappings: [], valueRoles: [] };
    const parsed = JSON.parse(raw);
    return {
      blockedMappings: Array.isArray(parsed?.blockedMappings) ? parsed.blockedMappings : [],
      valueRoles: Array.isArray(parsed?.valueRoles) ? parsed.valueRoles : [],
    };
  } catch {
    return { blockedMappings: [], valueRoles: [] };
  }
}

export function saveBrainMemory(memory: BrainAuditMemory): void {
  try {
    localStorage.setItem(BRAIN_MEMORY_KEY, JSON.stringify(memory));
  } catch {
    // Ignore storage quota errors
  }
}

export function recordBlockedMapping(
  memory: BrainAuditMemory,
  headerLabel: string,
  fieldKey: string,
  reason: string
): BrainAuditMemory {
  const headerNorm = normHeader(headerLabel);
  if (!headerNorm || !fieldKey) return memory;
  const exists = memory.blockedMappings.some(
    (m) => m.headerNorm === headerNorm && m.fieldKey === fieldKey
  );
  if (exists) return memory;
  const entry: BrainBlockedMapping = {
    id: `bm-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
    headerNorm,
    headerLabel: headerLabel.trim(),
    fieldKey,
    reason,
    createdAt: new Date().toISOString(),
  };
  return {
    ...memory,
    blockedMappings: [entry, ...memory.blockedMappings].slice(0, 200),
  };
}

export function isMappingBlockedByMemory(
  headerLabel: string,
  fieldKey: string,
  blockedMappings?: BrainBlockedMapping[]
): BrainBlockedMapping | null {
  if (!blockedMappings || blockedMappings.length === 0 || !fieldKey) return null;
  const hn = normHeader(headerLabel);
  if (!hn) return null;
  return (
    blockedMappings.find((m) => m.headerNorm === hn && m.fieldKey === fieldKey) || null
  );
}

export function removeBlockedMapping(
  memory: BrainAuditMemory,
  id: string
): BrainAuditMemory {
  return {
    ...memory,
    blockedMappings: memory.blockedMappings.filter((m) => m.id !== id),
  };
}

export function getValueRoleOverride(
  rawValue: string,
  memory?: BrainAuditMemory
): "person" | "business" | "city" | null {
  if (!memory || memory.valueRoles.length === 0) return null;
  const vn = normText(rawValue);
  if (!vn) return null;
  const hit = memory.valueRoles.find((r) => r.valueNorm === vn);
  return hit ? hit.role : null;
}

// ---------- Deep Offline Entity & Role Classifier (English + Urdu) ----------

const BUSINESS_EN_RE =
  /\b(traders?|trading|enterprises?|mart|super\s*store|general\s*store|departmental\s*store|store|medical|pharmacy|chemist|clinic|hospital|labs?|diagnostics?|autos?|motors?|workshop|garage|electronics?|mobiles?|telecom|communications?|hardware|sanitary|cement|steel|iron|tiles?|marbles?|granite|garments?|cloth|fabrics?|textiles?|tailors?|boutique|salon|parlour|parlor|bakery|bakers|sweets?|hotel|restaurant|cafe|catering|caterers|travels?|tours?|logistics|transport|goods|cargo|courier|agenc(?:y|ies)|brothers|bros\.?|&\s*sons|\bsons\b|associates?|consultants?|services?|solutions?|technolog(?:y|ies)|tech|builders?|developers?|real\s*estate|propert(?:y|ies)|construction|contractors?|engineering|industr(?:y|ies)|factory|mills?|flour|dairy|farms?|poultry|feeds?|seeds?|pesticides?|fertilizer|solar|energy|printers?|press|stationery|books?|optics?|jewel(?:l)?ers?|corp(?:oration)?|pvt\.?|ltd\.?|limited|llc|inc\.?|distributors?|distribution|wholesale|retail|furniture|plastics?|packaging|school|academy|college|institute|trust|foundation|ngo|m\/s)\b/i;

const BUSINESS_UR_RE =
  /(ٹریڈرز|ٹریڈنگ|انٹرپرائزز|سٹور|اسٹور|میڈیکل|فارمیسی|کلینک|ہسپتال|فوڈز|آٹوز|ورکشاپ|کپڑا|گارمنٹس|ٹیکسٹائل|بلڈرز|ایسوسی\s*ایٹس|سروسز|ایجنسی|برادرز|اینڈ\s*سنز|پرائیویٹ|لمیٹڈ|پراپرٹیز|فرنیچر|ٹیلیکام|کمیونیکیشن|شاپ|ہوٹل|بیکری|ملز|فیکٹری|ڈسٹری\s*بیوٹر|انڈسٹریز|ایجوکیشن|اکیڈمی|ٹرسٹ|کنسٹرکشن|انجینئرنگ|ٹرانسپورٹ|الیکٹرانکس|ماربل|ٹائلز|سینٹری|ہارڈویئر|سولر)/;

const PK_CITIES_EXTRA = new Set([
  "layyah", "chowk azam", "karor", "karor lal esan", "fatehpur", "chaubara",
  "multan", "lahore", "karachi", "islamabad", "rawalpindi", "faisalabad",
  "peshawar", "quetta", "hyderabad", "sukkur", "larkana", "nawabshah",
  "bahawalpur", "rahim yar khan", "sadiqabad", "khanpur", "liaquatpur",
  "muzaffargarh", "kot addu", "alipur", "jatoi", "dera ghazi khan", "dg khan",
  "taunsa", "rajanpur", "jampur", "bhakkar", "mianwali", "sargodha", "khushab",
  "jhang", "chiniot", "toba tek singh", "sahiwal", "okara", "pakpattan",
  "vehari", "lodhran", "khanewal", "gujranwala", "gujrat", "sialkot", "narowal",
  "hafizabad", "mandi bahauddin", "sheikhupura", "kasur", "nankana sahib",
  "attock", "chakwal", "jhelum", "abbottabad", "mansehra", "haripur", "mardan",
  "swabi", "nowshera", "charsadda", "kohat", "bannu", "dera ismail khan",
  "swat", "mingora", "dir", "chitral", "mirpur", "muzaffarabad", "gilgit",
  "skardu", "gwadar", "turbat", "khuzdar", "zhob", "sibi", "jacobabad",
  "shikarpur", "khairpur", "dadu", "thatta", "badin", "sanghar", "mirpurkhas",
  "umerkot", "tharparkar", "nankana", "burewala", "arifwala", "gojra", "kamalia",
  "لیہ", "چوک اعظم", "ملتان", "لاہور", "کراچی", "اسلام آباد", "راولپنڈی",
  "فیصل آباد", "پشاور", "کوئٹہ", "حیدرآباد", "بہاولپور", "ساہیوال", "سرگودھا",
]);

const STATUS_WORDS_RE =
  /^(single|joint|either\s*or\s*survivor|eos|self|sole|married|unmarried|divorced|widowed|male|female|other|muslim|christian|hindu|sikh|parsi|non[\s-]*muslim|pakistani|resident|non[\s-]*resident|yes|no|n\/a|na|nil|none|true|false|approved|pending|individual|personal|اکاؤنٹ|واحد|شادی\s*شدہ|غیر\s*شادی\s*شدہ|مرد|عورت|مسلمان|پاکستانی|جی\s*ہاں|نہیں)$/i;

const ACCOUNT_CATEGORY_RE =
  /^(?:nbp\s+)?(asaan|assan|asan|current|saving|savings|pls|home\s*remittance|e[\s-]*remittance|salary|salaried|business|basic\s*banking|digital|student|minor|pension|corporate)(\s+(current|saving|savings|account|a\/?c|bank|pls))*\s*$/i;

const ADDRESS_CUE_RE =
  /\b(ward|colony|mohallah|mohalla|street|st\.?|house|h\.?\s*no|chak|po|p\/o|post\s*office|tehsil|teh\.?|distt?\.?|district|road|rd\.?|block|blk|sector|phase|plaza|flat|floor|shop\s*no|near|opp|village|mouza|basti|town|scheme|city|گلی|محلہ|مکان|چک|تحصیل|ضلع|روڈ|کالونی|بستی|موضع)\b/i;

const NON_BUSINESS_OCCUPATION_RE =
  /(salaried|salary|govt|government|civil\s*servant|pension|pensioner|retired|student|house\s*wife|housewife|unemploy|dependent|minor|employee|teacher|clerk|constable|police|army|nurse|doctor)/i;

const PERSON_NAME_SAFE_RE =
  /^[\p{L}\s.'-]{3,55}$/u;

export function classifyBankingValue(
  rawValue: string,
  memory?: BrainAuditMemory
): ClassifiedBankingValue {
  const clean = rawValue.replace(/\s+/g, " ").trim();
  if (!clean) return { role: "unknown", confidence: 0 };

  const override = getValueRoleOverride(clean, memory);
  if (override) return { role: override, confidence: 100, cue: "learned override" };

  if (/^\d{5}-\d{7}-\d$/.test(clean)) return { role: "cnic", confidence: 98 };
  if (/^(?:\+92|0092|0)3\d{2}[-\s]?\d{7}$/.test(clean)) return { role: "mobile", confidence: 96 };
  if (/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(clean)) return { role: "email", confidence: 97 };
  if (!/^\d{1,4}$/.test(clean) && parseFlexibleDate(clean)) return { role: "date", confidence: 94 };
  if (/^(?:rs\.?|pkr|upto)?\s*[\d,.]+\s*(?:\/(?:year|month|yr|mo))?$/i.test(clean)) {
    return { role: "numeric", confidence: 90 };
  }

  if (STATUS_WORDS_RE.test(clean)) {
    return { role: "status", confidence: 96, cue: clean };
  }
  if (ACCOUNT_CATEGORY_RE.test(clean)) {
    return { role: "category", confidence: 93, cue: clean };
  }

  const lower = normText(clean);
  if (PK_CITIES_EXTRA.has(lower)) {
    return { role: "city", confidence: 95, cue: clean };
  }

  const semEntity = classifyValueEntity(clean);
  if (semEntity === "city" && clean.split(/\s+/).length <= 3) {
    return { role: "city", confidence: 90, cue: clean };
  }

  const enBiz = clean.match(BUSINESS_EN_RE);
  if (enBiz) {
    return { role: "business", confidence: 92, cue: enBiz[0] };
  }
  const urBiz = clean.match(BUSINESS_UR_RE);
  if (urBiz) {
    return { role: "business", confidence: 92, cue: urBiz[0] };
  }

  const words = clean.split(/\s+/);
  if (ADDRESS_CUE_RE.test(clean) && words.length >= 3) {
    return { role: "address", confidence: 88 };
  }

  if (PERSON_NAME_SAFE_RE.test(clean) && words.length >= 1 && words.length <= 5) {
    return { role: "person", confidence: words.length >= 2 ? 78 : 55 };
  }

  return { role: "unknown", confidence: 0 };
}

function isNonBusinessApplicant(values: Record<string, string>): boolean {
  const hay = [
    values.occupation || "",
    values.source_of_income || "",
    values.source_of_funds || "",
    values.employment_status || "",
    values.customer_type || "",
    values.nature_of_business || "",
  ]
    .join(" ")
    .toLowerCase();
  if (!hay.trim()) return false;
  if (detectProviderIsBusiness(values)) return false;
  return NON_BUSINESS_OCCUPATION_RE.test(hay);
}

// ---------- Deep Context Misplacement Audit (Pre-Fill) ----------

export function auditContextMisplacements(
  values: Record<string, string>,
  opts?: {
    packetType?: AccountPacketType;
    memory?: BrainAuditMemory;
  }
): AiAuditFinding[] {
  const findings: AiAuditFinding[] = [];
  const val = (k: string) => (values[k] ?? "").trim();
  const memory = opts?.memory;

  const title = val("title_of_account");
  const cnicName = val("name_as_per_cnic");
  const applicantName = cnicName || title;
  const fatherName = val("father_husband_name");
  const bizName = val("business_name") || val("name_of_business");
  const bizKey = val("business_name") ? "business_name" : "name_of_business";
  const employer = val("employer_name");
  const designation = val("designation");
  const occupation = val("occupation");
  const nokName = val("next_of_kin_name");
  const nokCnic = val("next_of_kin_cnic");
  const nokContact = val("next_of_kin_contact");
  const cnic = val("identity_no");
  const mobile = val("mobile_no");
  const presentCity = val("present_city");
  const presentAddr = val("present_address");
  const nonBusiness = isNonBusinessApplicant(values);
  const detectedPacket = opts?.packetType || detectAccountPacketType(values, false);

  const pushUnique = (f: AiAuditFinding) => {
    const exists = findings.some((x) => x.fieldKey === f.fieldKey && x.title === f.title);
    if (!exists) findings.push(f);
  };

  // 1. Business name mistakenly entered in Customer Name (CNIC)
  if (cnicName) {
    const cls = classifyBankingValue(cnicName, memory);
    if (cls.role === "business") {
      pushUnique({
        fieldKey: "name_as_per_cnic",
        severity: "error",
        title: "Business name inside CNIC Name",
        detail: `"${cnicName}" looks like a business/shop name (matched "${cls.cue}"), not an individual legal name as printed on CNIC.`,
        suggestedValue: "",
        action: "clear",
      });
    } else if (cls.role === "city" || cls.role === "status" || cls.role === "category") {
      pushUnique({
        fieldKey: "name_as_per_cnic",
        severity: "error",
        title: `Wrong value type in CNIC Name (${cls.role})`,
        detail: `"${cnicName}" looks like a ${cls.role} value instead of the applicant's legal name.`,
        suggestedValue: "",
        action: "clear",
      });
    }
  }

  // 2. Business name / City / Status / Category inside Title of Account
  if (title) {
    const cls = classifyBankingValue(title, memory);
    if (cls.role === "city" || cls.role === "status" || cls.role === "category") {
      pushUnique({
        fieldKey: "title_of_account",
        severity: "error",
        title: `Wrong value type in Account Title (${cls.role})`,
        detail: `"${title}" looks like a ${cls.role} value instead of an Account Title.`,
        suggestedValue: cnicName || "",
        action: cnicName ? "replace" : "clear",
      });
    } else if (cls.role === "business" && (nonBusiness || detectedPacket === "asaan" || detectedPacket === "salaried")) {
      pushUnique({
        fieldKey: "title_of_account",
        severity: "warning",
        title: "Business name in personal Account Title",
        detail: `"${title}" looks like a business/shop name (matched "${cls.cue}"), but this looks like an ${ACCOUNT_PACKET_LABELS[detectedPacket]} / non-business profile. Verify Title vs Business Name.`,
        suggestedValue: cnicName || "",
        action: cnicName ? "replace" : "clear",
      });
    }
  }

  // 3. Applicant's personal name mistakenly copied into Business Name / Employer Name
  if (bizName) {
    const cls = classifyBankingValue(bizName, memory);
    if (nonBusiness && applicantName && normText(bizName) === normText(applicantName)) {
      pushUnique({
        fieldKey: bizKey,
        severity: "error",
        title: "Customer name copied into Business Name",
        detail: `"${bizName}" matches the applicant's personal name, while occupation/source is non-business/salaried. Business Name should be blank.`,
        suggestedValue: "",
        action: "clear",
      });
    } else if (nonBusiness && cls.role === "person") {
      pushUnique({
        fieldKey: bizKey,
        severity: "warning",
        title: "Business Name filled on salaried/personal account",
        detail: `"${bizName}" is entered as Business Name on a non-business profile. Clear it unless the customer owns a business.`,
        suggestedValue: "",
        action: "clear",
      });
    } else if (cls.role === "city" || cls.role === "status" || cls.role === "category") {
      pushUnique({
        fieldKey: bizKey,
        severity: "error",
        title: `Wrong value in Business Name (${cls.role})`,
        detail: `"${bizName}" looks like a ${cls.role} value, not a business name.`,
        suggestedValue: "",
        action: "clear",
      });
    }
  }

  if (employer) {
    const cls = classifyBankingValue(employer, memory);
    if (applicantName && normText(employer) === normText(applicantName)) {
      pushUnique({
        fieldKey: "employer_name",
        severity: "error",
        title: "Applicant name entered as Employer",
        detail: `"${employer}" is the applicant's own name — leave Employer Name blank if not stated on the PDF.`,
        suggestedValue: "",
        action: "clear",
      });
    } else if (cls.role === "city" || cls.role === "status" || cls.role === "category") {
      pushUnique({
        fieldKey: "employer_name",
        severity: "error",
        title: `Wrong value in Employer Name (${cls.role})`,
        detail: `"${employer}" looks like a ${cls.role} value instead of an employer/organization name.`,
        suggestedValue: "",
        action: "clear",
      });
    }
  }

  // 4. Father/Husband Name checks (city, status, business, or duplicated applicant name)
  if (fatherName) {
    const cls = classifyBankingValue(fatherName, memory);
    if (cls.role === "city" || cls.role === "status" || cls.role === "category" || cls.role === "business") {
      pushUnique({
        fieldKey: "father_husband_name",
        severity: "error",
        title: `Wrong value in Father/Husband Name (${cls.role})`,
        detail: `"${fatherName}" looks like a ${cls.role} value${cls.cue ? ` ("${cls.cue}")` : ""}, not a father or husband's name.`,
        suggestedValue: "",
        action: "clear",
      });
    } else if (applicantName && normText(fatherName) === normText(applicantName)) {
      pushUnique({
        fieldKey: "father_husband_name",
        severity: "warning",
        title: "Father/Husband Name equals Applicant Name",
        detail: `Both fields say "${fatherName}". Confirm the PDF was not read into the wrong slot.`,
        suggestedValue: "",
      });
    }
  }

  // 5. Designation & Occupation contamination (e.g. "Single", "LAYYAH", "Current Account")
  if (designation) {
    const cls = classifyBankingValue(designation, memory);
    if (cls.role === "status" || cls.role === "city" || cls.role === "category") {
      pushUnique({
        fieldKey: "designation",
        severity: "error",
        title: `Invalid Designation (${cls.role} word)`,
        detail: `"${designation}" is a ${cls.role} term (often leaked from Operating Instructions or Marital Status). Leave blank if PDF has no designation.`,
        suggestedValue: "",
        action: "clear",
      });
    } else if (applicantName && normText(designation) === normText(applicantName)) {
      pushUnique({
        fieldKey: "designation",
        severity: "error",
        title: "Applicant name leaked into Designation",
        detail: `"${designation}" matches the applicant's name instead of a job title.`,
        suggestedValue: "",
        action: "clear",
      });
    }
  }

  if (occupation) {
    const cls = classifyBankingValue(occupation, memory);
    if (cls.role === "status" || cls.role === "city") {
      pushUnique({
        fieldKey: "occupation",
        severity: "error",
        title: `Invalid Occupation (${cls.role} word)`,
        detail: `"${occupation}" looks like a ${cls.role} word rather than an occupation.`,
        suggestedValue: "",
        action: "clear",
      });
    }
  }

  // 6. Next of Kin checks (cannot equal applicant name/CNIC; no city/status/business)
  if (nokName) {
    const cls = classifyBankingValue(nokName, memory);
    if (applicantName && normText(nokName) === normText(applicantName)) {
      pushUnique({
        fieldKey: "next_of_kin_name",
        severity: "error",
        title: "Next of Kin equals Applicant Name",
        detail: `Nominee/Next of Kin cannot be the applicant themselves ("${nokName}"). Leave empty if not provided.`,
        suggestedValue: "",
        action: "clear",
      });
    } else if (cls.role === "city" || cls.role === "status" || cls.role === "category" || cls.role === "business") {
      pushUnique({
        fieldKey: "next_of_kin_name",
        severity: "error",
        title: `Wrong value in Next of Kin (${cls.role})`,
        detail: `"${nokName}" looks like a ${cls.role} value rather than a person's name.`,
        suggestedValue: "",
        action: "clear",
      });
    }
  }

  if (nokCnic && cnic && nokCnic.replace(/\D/g, "") === cnic.replace(/\D/g, "") && cnic.replace(/\D/g, "").length === 13) {
    pushUnique({
      fieldKey: "next_of_kin_cnic",
      severity: "error",
      title: "Next of Kin CNIC equals Applicant CNIC",
      detail: `Nominee CNIC "${nokCnic}" is identical to the applicant's own CNIC.`,
      suggestedValue: "",
      action: "clear",
    });
  }

  if (nokContact && mobile) {
    const d1 = nokContact.replace(/\D/g, "").slice(-10);
    const d2 = mobile.replace(/\D/g, "").slice(-10);
    if (d1.length === 10 && d1 === d2) {
      pushUnique({
        fieldKey: "next_of_kin_contact",
        severity: "warning",
        title: "Nominee phone matches Applicant mobile",
        detail: `Both use "${mobile}". Confirm whether a separate nominee contact exists on the PDF.`,
        suggestedValue: "",
      });
    }
  }

  // 7. City vs Full Address confusion
  if (presentCity && (ADDRESS_CUE_RE.test(presentCity) || presentCity.split(/\s+/).length >= 5)) {
    pushUnique({
      fieldKey: "present_city",
      severity: "warning",
      title: "Full address placed in City field",
      detail: `"${presentCity.slice(0, 48)}${presentCity.length > 48 ? "…" : ""}" looks like a street/colony address rather than a city name.`,
      suggestedValue: "",
    });
  }

  if (presentAddr && presentAddr.split(/\s+/).length <= 2 && classifyBankingValue(presentAddr, memory).role === "city") {
    pushUnique({
      fieldKey: "present_address",
      severity: "warning",
      title: "Address contains only a city name",
      detail: `"${presentAddr}" looks truncated — check the PDF for the full house/ward/colony address.`,
      suggestedValue: "",
    });
  }

  // 8. Account Number vs IBAN / Date / CNIC sanity (never accept IBAN, dates, or dashed CNIC)
  const accNo = val("account_number");
  if (accNo) {
    const compact = accNo.replace(/\s+/g, "");
    if (/^[A-Z]{2}\d{2}[A-Z0-9]{11,30}$/i.test(compact)) {
      pushUnique({
        fieldKey: "account_number",
        severity: "error",
        title: "IBAN placed in Account Number",
        detail: `"${accNo}" is an IBAN rather than a plain bank account number. Clear it or keep only the local account number.`,
        suggestedValue: "",
        action: "clear",
      });
    } else if (parseFlexibleDate(accNo) !== null) {
      pushUnique({
        fieldKey: "account_number",
        severity: "error",
        title: "Date placed in Account Number",
        detail: `"${accNo}" looks like a date (possibly Account Opening Date) instead of an Account Number.`,
        suggestedValue: "",
        action: "clear",
      });
    } else if (/^\d{5}-\d{7}-\d$/.test(accNo)) {
      pushUnique({
        fieldKey: "account_number",
        severity: "error",
        title: "CNIC placed in Account Number",
        detail: `"${accNo}" is a 13-digit CNIC, not an Account Number.`,
        suggestedValue: "",
        action: "clear",
      });
    }
  }

  // 9. Gender validity check (NEVER guess/infer from CNIC digit or name — only reject non-gender text!)
  const genderVal = val("gender");
  if (genderVal && !/^(male|female|m|f|transgender|other|مرد|عورت)$/i.test(genderVal)) {
    pushUnique({
      fieldKey: "gender",
      severity: "error",
      title: "Invalid value in Gender",
      detail: `"${genderVal}" is not a valid Gender value. Leave Gender blank unless explicitly shown on the PDF scan.`,
      suggestedValue: "",
      action: "clear",
    });
  }

  // 10. Email & Mobile format cross-check
  const emailVal = val("email_address");
  if (emailVal && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(emailVal)) {
    pushUnique({
      fieldKey: "email_address",
      severity: "error",
      title: "Invalid Email Address",
      detail: `"${emailVal}" is not a valid email format (may have leaked from a physical/branch address).`,
      suggestedValue: "",
      action: "clear",
    });
  }
  if (mobile && /^\d{5}-\d{7}-\d$/.test(mobile)) {
    pushUnique({
      fieldKey: "mobile_no",
      severity: "error",
      title: "CNIC placed in Mobile No",
      detail: `"${mobile}" is a CNIC number, not a phone number.`,
      suggestedValue: "",
      action: "clear",
    });
  }

  // 11. YES/NO checkbox leak into text/name/card-name fields
  const cardName = val("name_on_debit_card");
  if (cardName && /^(yes|no|y|n|required|not\s*required|n\/?a|none|nil)$/i.test(cardName)) {
    pushUnique({
      fieldKey: "name_on_debit_card",
      severity: "error",
      title: "Checkbox value in Name on Debit Card",
      detail: `"${cardName}" looks like a Yes/No checkbox rather than the name to print on the card.`,
      suggestedValue: "",
      action: "clear",
    });
  }

  // 12. Chronological banking date sanity checks
  const dobD = parseFlexibleDate(val("date_of_birth"));
  const issueD = parseFlexibleDate(val("cnic_issue_date"));
  const expiryRaw = val("cnic_expiry_date");
  const expiryD = /^(life\s*time|lifetime)$/i.test(expiryRaw) ? null : parseFlexibleDate(expiryRaw);
  const openD = parseFlexibleDate(val("opening_date"));
  const todayMs = Date.now();
  const toMs = (d: Date) => d.getTime();

  if (dobD && toMs(dobD) > todayMs) {
    pushUnique({
      fieldKey: "date_of_birth",
      severity: "error",
      title: "Date of Birth is in the future",
      detail: `"${val("date_of_birth")}" is after today's date.`,
      suggestedValue: "",
    });
  }
  if (dobD && issueD && toMs(issueD) < toMs(dobD)) {
    pushUnique({
      fieldKey: "cnic_issue_date",
      severity: "error",
      title: "CNIC Issue Date is before DOB",
      detail: `Issue Date "${val("cnic_issue_date")}" cannot be earlier than Date of Birth "${val("date_of_birth")}".`,
      suggestedValue: "",
    });
  }
  if (issueD && expiryD && toMs(expiryD) < toMs(issueD)) {
    pushUnique({
      fieldKey: "cnic_expiry_date",
      severity: "error",
      title: "CNIC Expiry Date is before Issue Date",
      detail: `Expiry Date "${expiryRaw}" cannot be earlier than Issue Date "${val("cnic_issue_date")}".`,
      suggestedValue: "",
    });
  }
  if (dobD && openD && toMs(openD) < toMs(dobD)) {
    pushUnique({
      fieldKey: "opening_date",
      severity: "error",
      title: "Account Opening Date is before DOB",
      detail: `Opening Date "${val("opening_date")}" cannot be earlier than Date of Birth "${val("date_of_birth")}".`,
      suggestedValue: "",
    });
  }

  // 13. Title of Account vs Opening Date strict sanity checks
  const openRaw = val("opening_date");
  if (openRaw && parseFlexibleDate(openRaw) === null) {
    pushUnique({
      fieldKey: "opening_date",
      severity: "error",
      title: "Non-date value in Account Opening Date",
      detail: `"${openRaw}" is not a valid date (may have mixed with Account Title or Account Number).`,
      suggestedValue: "",
      action: "clear",
    });
  }
  if (title && parseFlexibleDate(title) !== null) {
    pushUnique({
      fieldKey: "title_of_account",
      severity: "error",
      title: "Date placed in Title of Account",
      detail: `"${title}" is a date (likely Account Opening Date), not an Account Title.`,
      suggestedValue: cnicName || "",
      action: cnicName ? "replace" : "clear",
    });
  }

  // 14. Branch Code vs Branch Name strict separation checks
  const branchCodeVal = val("branch_code");
  const branchNameVal = val("branch_name");
  if (branchCodeVal) {
    if (hasCombinedBranchCodeAndName(branchCodeVal)) {
      const sp = splitBranchCodeAndName(branchCodeVal);
      pushUnique({
        fieldKey: "branch_code",
        severity: "error",
        title: "Branch Code contains Branch Name",
        detail: `"${branchCodeVal}" mixes code and name — keep only "${sp.code}" in Branch Code.`,
        suggestedValue: sp.code,
        action: "replace",
      });
    } else if (!/\d/.test(branchCodeVal)) {
      pushUnique({
        fieldKey: "branch_code",
        severity: "error",
        title: "Branch Code has no digits",
        detail: `"${branchCodeVal}" looks like a Branch Name rather than a numeric Branch Code.`,
        suggestedValue: "",
        action: "clear",
      });
    }
  }
  if (branchNameVal) {
    if (hasCombinedBranchCodeAndName(branchNameVal)) {
      const sp = splitBranchCodeAndName(branchNameVal);
      pushUnique({
        fieldKey: "branch_name",
        severity: "error",
        title: "Branch Name contains Branch Code",
        detail: `"${branchNameVal}" mixes code and name — keep only "${sp.name}" in Branch Name.`,
        suggestedValue: sp.name,
        action: "replace",
      });
    } else if (isPureBranchCode(branchNameVal)) {
      pushUnique({
        fieldKey: "branch_name",
        severity: "error",
        title: "Branch Code placed in Branch Name",
        detail: `"${branchNameVal}" is a Branch Code, not a Branch Name.`,
        suggestedValue: "",
        action: "clear",
      });
    }
  }

  // 15. Present Address vs Business/Employer Address collision warning
  const bizAddr = val("business_address") || val("employer_address");
  if (presentAddr && bizAddr && normText(presentAddr) === normText(bizAddr)) {
    pushUnique({
      fieldKey: val("business_address") ? "business_address" : "employer_address",
      severity: "warning",
      title: "Business Address matches Present Address",
      detail: "Both fields contain the exact same address — verify the office/business address on the PDF.",
      suggestedValue: "",
    });
  }

  return findings;
}

// ---------- Excel Workbook Context & Form-Study Auditor ----------

function isHeaderBusinessName(normH: string): boolean {
  return (
    /\b(business|company|firm|shop|store|enterprise|employer)\b/i.test(normH) &&
    !/\b(address|adress|nature|type|phone|contact|email|income|sector|group)\b/i.test(normH)
  );
}

function isHeaderPersonName(normH: string): boolean {
  return (
    (/\b(customer\s*name|applicant\s*name|holder\s*name|name\s*as\s*per\s*cnic|full\s*name)\b/i.test(normH) ||
      /^name$/.test(normH)) &&
    !/(father|husband|mother|kin|nominee|branch|bank|employer|company|business|firm|shop|provider|title|officer|manager)/i.test(normH)
  );
}

function isHeaderAccountTitle(normH: string): boolean {
  return /\b(title\s+of\s+(the\s+)?account|account\s+title|a\/?c\s+title|act\s+title)\b|^title$/i.test(normH);
}

function isHeaderFather(normH: string): boolean {
  return /\b(father|husband|s\s*\/\s*o|d\s*\/\s*o|w\s*\/\s*o)\b/i.test(normH);
}

function isHeaderDesignation(normH: string): boolean {
  return /\b(designation|desig|rank|post|job\s*title)\b/i.test(normH);
}

function isHeaderCnic(normH: string): boolean {
  return (
    /\b(cnic|nic|snic|nicop|identity\s*no|identity\s*number)\b/i.test(normH) &&
    !/\b(date|dt|issue|issued|issuance|expiry|expired|exp|valid|validity|doi|doe|copy|type|status|front|back|image|photo)\b/i.test(normH)
  );
}

function isHeaderCnicDate(normH: string): boolean {
  return (
    /\b(cnic|nic|snic|nicop|id|identity)\b/i.test(normH) &&
    /\b(date|dt|issue|issued|issuance|expiry|expired|exp|valid|validity|doi|doe)\b/i.test(normH)
  );
}

function isHeaderAccountNumber(normH: string): boolean {
  return (
    /\b(account|acct|acc|a\/?c)\s*(no|num|number|#)\b/i.test(normH) &&
    !/\b(iban|opening|date|status|category|mode|mandate|type|title|officer|branch)\b/i.test(normH)
  );
}

function isHeaderOpeningDate(normH: string): boolean {
  return /\b(opening\s*date|date\s+of\s+opening|a\/?c\s*opening(\s*date)?|account\s*opening(\s*date)?)\b/i.test(normH);
}

function isHeaderGender(normH: string): boolean {
  return /^(gender|sex|jins)$|\b(gender|sex)\b/i.test(normH);
}

function isHeaderEmail(normH: string): boolean {
  return /\b(email|e-?mail)\b/i.test(normH) && !/\b(branch|office|employer|business)\s+address\b/i.test(normH);
}

function isHeaderBranchCode(normH: string): boolean {
  return /\b(branch|br)\s*(code|cd|no|number|#)\b/i.test(normH) && !/\bname\b/i.test(normH);
}

function isHeaderBranchName(normH: string): boolean {
  return (/\b(branch|br)\s*name\b|\bname\s+of\s+(the\s+)?branch\b|\bopening\s+branch\b/i.test(normH)) && !/\b(code|cd|address|adress)\b/i.test(normH);
}

export function auditWorkbookFillWithMiniBrain(params: {
  profile: WorkbookProfile;
  extractedValues: Record<string, string>;
  selectedFieldKeys?: Set<string>;
  writtenChanges?: CellWriteAudit[];
  packetType?: AccountPacketType;
  activeFormSheetNames?: Set<string> | null;
  memory?: BrainAuditMemory;
}): WorkbookAuditResult {
  const {
    profile,
    extractedValues,
    selectedFieldKeys,
    writtenChanges,
    packetType,
    activeFormSheetNames,
    memory,
  } = params;

  const findings: WorkbookAuditFinding[] = [];
  const masterSheet = profile.sheets.find((s) => s.name === profile.masterSheetName);
  const linkedFormSheets = profile.sheets.filter(
    (s) => s.name !== profile.masterSheetName && (s.linkedToMaster || s.formulaLinkCount > 0)
  ).length;
  const detectedPacket = detectAccountPacketType(extractedValues, false);
  const nonBusiness = isNonBusinessApplicant(extractedValues);
  const applicantName = (
    extractedValues.name_as_per_cnic ||
    extractedValues.title_of_account ||
    ""
  ).trim();

  const seenIds = new Set<string>();
  const add = (f: WorkbookAuditFinding) => {
    if (seenIds.has(f.id)) return;
    seenIds.add(f.id);
    findings.push(f);
  };

  // 1. Audit columns & headers against mapped field keys and preview/written values
  const colsToAudit = masterSheet ? masterSheet.columns.filter((c) => !c.isFormulaColumn) : [];
  let checkedCells = 0;

  // Map written values by cellRef/header for post-fill accuracy
  const writtenByHeader = new Map<string, CellWriteAudit>();
  if (writtenChanges && writtenChanges.length > 0) {
    for (const wc of writtenChanges) {
      writtenByHeader.set(normHeader(wc.matchedLabel), wc);
    }
  }

  for (const col of colsToAudit) {
    const fieldKey = col.mappedFieldKey;
    if (!fieldKey) continue;
    if (selectedFieldKeys && !selectedFieldKeys.has(fieldKey)) continue;

    const hn = normHeader(col.header);
    const written = writtenByHeader.get(hn);
    const value = (written ? written.newValue : extractedValues[fieldKey] ?? "").trim();
    const cellRef = written?.cellRef || col.valueCellAddress || col.letter;
    checkedCells += 1;

    // 1a. Blocked by learned Mini Brain memory
    const blocked = isMappingBlockedByMemory(col.header, fieldKey, memory?.blockedMappings);
    if (blocked) {
      add({
        id: `mem-${hn}-${fieldKey}`,
        severity: "error",
        category: "memory",
        title: `Blocked by learned rule`,
        detail: `You previously taught SheetBridge not to fill "${col.header}" from "${fieldKey}".`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canSkipMapping: true,
      });
    }

    // 1b. Header vs mapped field semantic contradiction
    if (
      isHeaderBusinessName(hn) &&
      (fieldKey === "name_as_per_cnic" || fieldKey === "title_of_account" || fieldKey === "father_husband_name")
    ) {
      add({
        id: `map-biz-${hn}`,
        severity: "error",
        category: "mapping",
        title: `Personal field mapped to business column`,
        detail: `Excel header "${col.header}" expects a business/employer name, but is mapped to "${fieldKey}".`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canSkipMapping: true,
      });
    } else if (
      /\b(father|husband|s\s*\/\s*o|w\s*\/\s*o|d\s*\/\s*o)\b/i.test(hn) &&
      /\b(funds?\s*provider|provider)\b/i.test(hn) &&
      fieldKey === "funds_provider_name"
    ) {
      add({
        id: `map-fp-father-${hn}`,
        severity: "error",
        category: "mapping",
        title: `Funds Provider name mapped to father-name column`,
        detail: `Excel header "${col.header}" expects the Funds Provider's Father/Husband name, but is mapped to "funds_provider_name". Remap it to "funds_provider_father_name".`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canSkipMapping: true,
      });
    } else if (
      isHeaderPersonName(hn) &&
      (fieldKey === "business_name" || fieldKey === "employer_name" || fieldKey === "present_city")
    ) {
      add({
        id: `map-person-${hn}`,
        severity: "error",
        category: "mapping",
        title: `Wrong field mapped to Customer Name`,
        detail: `Excel header "${col.header}" expects the customer's legal name, but is mapped to "${fieldKey}".`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canSkipMapping: true,
      });
    } else if (
      isHeaderAccountTitle(hn) &&
      (fieldKey === "father_husband_name" ||
        fieldKey === "present_city" ||
        fieldKey === "identity_no" ||
        fieldKey === "opening_date" ||
        fieldKey === "account_number")
    ) {
      add({
        id: `map-title-${hn}`,
        severity: "error",
        category: "mapping",
        title: `Wrong field mapped to Account Title`,
        detail: `Excel header "${col.header}" expects Account Title, but is mapped to "${fieldKey}".`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canSkipMapping: true,
      });
    } else if (
      isHeaderOpeningDate(hn) &&
      (fieldKey === "title_of_account" || fieldKey === "account_number" || fieldKey === "name_as_per_cnic")
    ) {
      add({
        id: `map-opendate-${hn}`,
        severity: "error",
        category: "mapping",
        title: `Wrong field mapped to Account Opening Date`,
        detail: `Excel header "${col.header}" expects Opening Date, but is mapped to "${fieldKey}".`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canSkipMapping: true,
      });
    } else if (
      isHeaderFather(hn) &&
      (fieldKey === "title_of_account" || fieldKey === "name_as_per_cnic" || fieldKey === "present_city")
    ) {
      add({
        id: `map-father-${hn}`,
        severity: "error",
        category: "mapping",
        title: `Wrong field mapped to Father/Husband Name`,
        detail: `Excel header "${col.header}" expects Father/Husband Name, but is mapped to "${fieldKey}".`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canSkipMapping: true,
      });
    }

    if (!value) continue;

    // 1c. Written/preview value role vs Excel column header role
    const cls = classifyBankingValue(value, memory);

    if (isHeaderBusinessName(hn)) {
      if (nonBusiness && applicantName && normText(value) === normText(applicantName)) {
        add({
          id: `val-biz-self-${hn}`,
          severity: "error",
          category: "value-role",
          title: `Applicant name entered in "${col.header}"`,
          detail: `"${value}" matches the customer's personal name on a salaried/non-business account. Clear this cell or skip the mapping.`,
          cellRef,
          colHeader: col.header,
          fieldKey,
          writtenValue: value,
          canClearField: true,
          canSkipMapping: true,
        });
      } else if (cls.role === "city" || cls.role === "status" || cls.role === "category") {
        add({
          id: `val-biz-bad-${hn}`,
          severity: "error",
          category: "value-role",
          title: `Wrong value type in "${col.header}"`,
          detail: `"${value}" looks like a ${cls.role} value instead of a business/employer name.`,
          cellRef,
          colHeader: col.header,
          fieldKey,
          writtenValue: value,
          canClearField: true,
        });
      }
    }

    if (isHeaderPersonName(hn) || isHeaderAccountTitle(hn)) {
      if (cls.role === "business" && (isHeaderPersonName(hn) || nonBusiness || detectedPacket === "asaan" || detectedPacket === "salaried")) {
        add({
          id: `val-biz-in-name-${hn}`,
          severity: isHeaderPersonName(hn) ? "error" : "warning",
          category: "value-role",
          title: `Business name inside "${col.header}"`,
          detail: `"${value}" looks like a business/shop name (matched "${cls.cue}"). Verify whether this belongs in the Business Name column instead.`,
          cellRef,
          colHeader: col.header,
          fieldKey,
          writtenValue: value,
          canClearField: isHeaderPersonName(hn),
        });
      } else if (cls.role === "city" || cls.role === "status" || cls.role === "category") {
        add({
          id: `val-bad-name-${hn}`,
          severity: "error",
          category: "value-role",
          title: `Wrong value in "${col.header}" (${cls.role})`,
          detail: `"${value}" looks like a ${cls.role} value instead of a customer name/title.`,
          cellRef,
          colHeader: col.header,
          fieldKey,
          writtenValue: value,
          canClearField: true,
        });
      }
    }

    if (isHeaderFather(hn) && (cls.role === "city" || cls.role === "status" || cls.role === "business")) {
      add({
        id: `val-bad-father-${hn}`,
        severity: "error",
        category: "value-role",
        title: `Wrong value in "${col.header}" (${cls.role})`,
        detail: `"${value}" looks like a ${cls.role} value instead of a father/husband name.`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canClearField: true,
      });
    }

    if (isHeaderDesignation(hn) && (cls.role === "status" || cls.role === "city" || cls.role === "category")) {
      add({
        id: `val-bad-desig-${hn}`,
        severity: "error",
        category: "value-role",
        title: `Invalid Designation in "${col.header}"`,
        detail: `"${value}" is a ${cls.role} term (likely from Operating Instructions or Marital Status).`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canClearField: true,
      });
    }

    if (isHeaderCnic(hn) && cls.role !== "cnic" && value.replace(/\D/g, "").length !== 13) {
      add({
        id: `val-bad-cnic-${hn}`,
        severity: "error",
        category: "value-role",
        title: `Non-CNIC value in "${col.header}"`,
        detail: `"${value}" does not have 13 digits expected for a CNIC field.`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
      });
    }

    if (isHeaderCnicDate(hn) && value) {
      const valTrim = value.trim();
      const isLifetimeExpiry =
        /\b(expir\w*|exp|valid\w*|doe)\b/i.test(hn) &&
        /^(life\s*time|lifetime|permanent|n\/?a|none|nil|-+)$/i.test(valTrim);
      if (
        /^\d{5}-\d{7}-\d$/.test(valTrim) ||
        (valTrim.replace(/\D/g, "").length === 13 && parseFlexibleDate(valTrim) === null)
      ) {
        add({
          id: `val-bad-cnic-date-${hn}`,
          severity: "error",
          category: "value-role",
          title: `CNIC number in "${col.header}"`,
          detail: `"${valTrim}" looks like a 13-digit CNIC number instead of a valid Issue/Expiry date.`,
          cellRef,
          colHeader: col.header,
          fieldKey,
          writtenValue: valTrim,
          canClearField: true,
        });
      } else if (!isLifetimeExpiry && parseFlexibleDate(valTrim) === null) {
        add({
          id: `val-invalid-cnic-date-${hn}`,
          severity: "warning",
          category: "value-role",
          title: `Unrecognized date in "${col.header}"`,
          detail: `"${valTrim}" does not look like a valid Issue/Expiry date (expected DD-MM-YYYY or YYYY-MM-DD).`,
          cellRef,
          colHeader: col.header,
          fieldKey,
          writtenValue: valTrim,
          canClearField: true,
        });
      }
    }

    if (
      isHeaderOpeningDate(hn) &&
      (fieldKey === "account_number" || fieldKey === "title_of_account" || parseFlexibleDate(value) === null)
    ) {
      add({
        id: `val-bad-open-${hn}`,
        severity: "error",
        category: "value-role",
        title: `Wrong value in "${col.header}"`,
        detail: `"${value}" is not a valid date — Account Opening Date must never receive an Account Title or Account Number.`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canClearField: true,
        canSkipMapping: fieldKey === "account_number" || fieldKey === "title_of_account",
      });
    }

    if (isHeaderAccountTitle(hn) && parseFlexibleDate(value) !== null) {
      add({
        id: `val-date-in-title-${hn}`,
        severity: "error",
        category: "value-role",
        title: `Date placed in "${col.header}"`,
        detail: `"${value}" looks like an Account Opening Date instead of an Account Title.`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canClearField: true,
      });
    }

    if (isHeaderBranchCode(hn) && (hasCombinedBranchCodeAndName(value) || !/\d/.test(value))) {
      add({
        id: `val-bad-brcode-${hn}`,
        severity: "error",
        category: "value-role",
        title: `Branch Name mixed into "${col.header}"`,
        detail: `"${value}" should contain only the numeric Branch Code, not the Branch Name.`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canClearField: true,
      });
    }

    if (isHeaderBranchName(hn) && (hasCombinedBranchCodeAndName(value) || isPureBranchCode(value))) {
      add({
        id: `val-bad-brname-${hn}`,
        severity: "error",
        category: "value-role",
        title: `Branch Code mixed into "${col.header}"`,
        detail: `"${value}" should contain only the Branch Name, not the Branch Code.`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canClearField: true,
      });
    }

    if (
      isHeaderAccountNumber(hn) &&
      (/^[A-Z]{2}\d{2}[A-Z0-9]{11,30}$/i.test(value.replace(/\s+/g, "")) ||
        parseFlexibleDate(value) !== null ||
        /^\d{5}-\d{7}-\d$/.test(value))
    ) {
      add({
        id: `val-bad-accno-${hn}`,
        severity: "error",
        category: "value-role",
        title: `Invalid Account Number in "${col.header}"`,
        detail: `"${value}" looks like an IBAN, date, or CNIC instead of a plain account number.`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canClearField: true,
      });
    }

    if (isHeaderGender(hn) && !/^(male|female|m|f|transgender|other|مرد|عورت)$/i.test(value)) {
      add({
        id: `val-bad-gender-${hn}`,
        severity: "error",
        category: "value-role",
        title: `Invalid Gender value in "${col.header}"`,
        detail: `"${value}" is not an explicit Gender value. Leave blank if absent in PDF.`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canClearField: true,
      });
    }

    if (isHeaderEmail(hn) && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(value)) {
      add({
        id: `val-bad-email-${hn}`,
        severity: "error",
        category: "value-role",
        title: `Invalid Email in "${col.header}"`,
        detail: `"${value}" is not a valid email address.`,
        cellRef,
        colHeader: col.header,
        fieldKey,
        writtenValue: value,
        canClearField: true,
      });
    }
  }

  // 2. Form-Study, Sentence-Context Role Checks & Minor/Major/Dependent Funding Intelligence
  const applicantStatus = classifyApplicantStatus(extractedValues);
  const primaryNameNorm = normText(
    (extractedValues.name_as_per_cnic || extractedValues.title_of_account || "").trim()
  );
  const primaryCnicDigits = (extractedValues.identity_no || "").replace(/\D/g, "");

  for (const col of colsToAudit) {
    if (col.isFormulaColumn) continue;
    const fieldKey = (col.mappedFieldKey || "").trim();
    const cellRef =
      masterSheet?.layoutKind === "vertical-kv" && col.valueCellAddress
        ? col.valueCellAddress
        : col.letter;
    const value = (extractedValues[fieldKey] || "").trim();
    const role = col.expectedEntityRole;
    const sampleCtx = col.tracedFormContexts?.[0];
    if (!role || !sampleCtx) continue;

    const isPrimaryCustomerKey =
      /^(name_as_per_cnic|title_of_account|identity_no|father_husband_name|present_address|permanent_address|mobile_no)$/.test(
        fieldKey
      );
    const isFpKey = /^(funds_provider_|funds_from$)/.test(fieldKey);
    const isRemitKey = /^(remitter_|remittance_)/.test(fieldKey);
    const snippet = `"${sampleCtx.sentence.slice(0, 96)}" (${sampleCtx.sheetName})`;

    if (role === "funds-provider") {
      if (isPrimaryCustomerKey) {
        add({
          id: `ctx-role-fp-map-${cellRef}`,
          severity: "error",
          category: "form-study",
          title: `Customer field lands in Funds Provider line`,
          detail: `Excel "${col.header}" (${cellRef}) is mapped to "${fieldKey}", but Form line reads: ${snippet}. Remap it to a Funds Provider field.`,
          cellRef,
          colHeader: col.header,
          fieldKey,
          writtenValue: value,
          canSkipMapping: true,
        });
      } else if (value && isFpKey) {
        const valDigits = value.replace(/\D/g, "");
        if (
          (fieldKey === "funds_provider_name" && primaryNameNorm && normText(value) === primaryNameNorm) ||
          (fieldKey === "funds_provider_cnic" && primaryCnicDigits.length === 13 && valDigits === primaryCnicDigits)
        ) {
          add({
            id: `ctx-role-fp-dup-${cellRef}`,
            severity: "error",
            category: "value-role",
            title: `Customer's own value in Funds Provider slot`,
            detail: `"${value}" matches the applicant's own info, but Form line reads: ${snippet}. Verify who is actually providing the funds.`,
            cellRef,
            colHeader: col.header,
            fieldKey,
            writtenValue: value,
            canClearField: true,
          });
        }
      }
    } else if (role === "remitter") {
      if (isPrimaryCustomerKey) {
        add({
          id: `ctx-role-rm-map-${cellRef}`,
          severity: "error",
          category: "form-study",
          title: `Customer field lands in Remitter line`,
          detail: `Excel "${col.header}" (${cellRef}) is mapped to "${fieldKey}", but Form line reads: ${snippet}. Remap it to a Remitter field.`,
          cellRef,
          colHeader: col.header,
          fieldKey,
          writtenValue: value,
          canSkipMapping: true,
        });
      } else if (value && isRemitKey) {
        const valDigits = value.replace(/\D/g, "");
        if (
          (fieldKey === "remitter_name" && primaryNameNorm && normText(value) === primaryNameNorm) ||
          (fieldKey === "remitter_cnic" && primaryCnicDigits.length === 13 && valDigits === primaryCnicDigits)
        ) {
          add({
            id: `ctx-role-rm-dup-${cellRef}`,
            severity: "error",
            category: "value-role",
            title: `Customer's own value in Remitter slot`,
            detail: `"${value}" matches the applicant's own info, but Form line reads: ${snippet}. Confirm the overseas Remitter details.`,
            cellRef,
            colHeader: col.header,
            fieldKey,
            writtenValue: value,
            canClearField: true,
          });
        }
      }
    } else if (role === "customer" && (isFpKey || isRemitKey)) {
      const senLow = sampleCtx.sentence.toLowerCase();
      const hdrLow = (col.header || "").toLowerCase();
      const isReceivingFundsLine =
        isFpKey &&
        (/\b(funds?\s*provider|funds?\s+from|source\s+of\s+fund|in\s+capacity\s+of|provider)\b/i.test(hdrLow) ||
          /\b(who\s+supports?\s+me|supports?\s+me\s+financially|funds?\s+to\s+be\s+received|come\s+from\s+my|will\s+come\s+from|his\s+name\s+is|her\s+name\s+is|s\/o\s+w\/o\s+d\/o|provided\s+by|financially)\b/i.test(senLow));
      const isSendingRemitLine =
        isRemitKey &&
        (/\b(remitter|remittance|sender)\b/i.test(hdrLow) ||
          /\b(remitter|remittance|sender|sending\s+from)\b/i.test(senLow));

      if (!isReceivingFundsLine && !isSendingRemitLine) {
        add({
          id: `ctx-role-cust-map-${cellRef}`,
          severity: "error",
          category: "form-study",
          title: `Secondary person mapped into Customer form line`,
          detail: `Excel "${col.header}" (${cellRef}) is mapped to "${fieldKey}", but Form line reads: ${snippet}. Customer lines should receive the customer's own info.`,
          cellRef,
          colHeader: col.header,
          fieldKey,
          writtenValue: value,
          canSkipMapping: true,
        });
      }
    }
  }

  // Minor vs Major & Unemployed / Student / Housewife funding context check
  if (applicantStatus.needsFundsProvider) {
    const missingFp: string[] = [];
    if (!(extractedValues.funds_provider_name || "").trim()) missingFp.push("Funds Provider Name");
    if (!(extractedValues.funds_provider_cnic || "").trim()) missingFp.push("Funds Provider CNIC");
    if (missingFp.length > 0) {
      add({
        id: "ctx-dependent-needs-fp",
        severity: "warning",
        category: "form-study",
        title: `Dependent applicant needs Funds Provider info`,
        detail: `Profile reads as ${applicantStatus.labels.join(" · ")}. Missing ${missingFp.join(" & ")} — add the major earning parent/spouse/guardian providing funds.`,
      });
    }
    if (applicantStatus.isMinor && packetType && packetType !== "joint-minor-eos") {
      add({
        id: "ctx-minor-packet-mismatch",
        severity: "warning",
        category: "form-study",
        title: `Minor applicant (${applicantStatus.ageYears} yrs) on non-Minor packet`,
        detail: `Applicant is under 18. Switch Account Type to "Joint Minor / Dependent (E/S)" so Guardian/Funds Provider forms stay included.`,
      });
    }
  }

  if (packetType && detectedPacket !== packetType && Object.values(extractedValues).some((v) => v.trim())) {
    const hasExplicitType = Boolean(
      (extractedValues.account_type || "").trim() || (extractedValues.occupation || "").trim()
    );
    if (hasExplicitType) {
      add({
        id: `form-packet-mismatch`,
        severity: "warning",
        category: "form-study",
        title: `Account packet type may mismatch data`,
        detail: `Extracted data reads like "${ACCOUNT_PACKET_LABELS[detectedPacket]}", while "${ACCOUNT_PACKET_LABELS[packetType]}" is selected.`,
      });
    }
  }

  if (activeFormSheetNames && activeFormSheetNames.size > 0 && packetType) {
    const sheetByName = new Map(profile.sheets.map((s) => [s.name, s]));
    const names = Array.from(activeFormSheetNames);
    if (packetType !== "remittance") {
      const remit = names.filter(
        (n) =>
          /(remit|remittance|e[\s-]*remit)/i.test(n) ||
          sheetByName.get(n)?.formContext?.formPurpose === "remittance"
      );
      if (remit.length > 0) {
        add({
          id: `form-remit-extra`,
          severity: "warning",
          category: "form-study",
          title: `Remittance form selected on ${ACCOUNT_PACKET_LABELS[packetType]}`,
          detail: `"${remit.join(", ")}" reads as a Home Remittance form — normally used only for Remittance accounts.`,
        });
      }
    }
    if (packetType === "salaried" || packetType === "asaan") {
      const visit = names.filter(
        (n) =>
          /(visit\s*report|business\s*visit)/i.test(n) ||
          sheetByName.get(n)?.formContext?.formPurpose === "business-visit"
      );
      if (visit.length > 0) {
        add({
          id: `form-visit-extra`,
          severity: "warning",
          category: "form-study",
          title: `Business Visit Report selected on ${ACCOUNT_PACKET_LABELS[packetType]}`,
          detail: `"${visit.join(", ")}" reads as a Business Visit Report — normally required only for Business / Self-Employed accounts.`,
        });
      }
    }
    if (applicantStatus.isMajor && applicantStatus.isIndependentEarner) {
      const depForms = names.filter((n) => {
        const p = sheetByName.get(n)?.formContext?.formPurpose;
        return p === "funds-provider" || p === "dependent-declaration";
      });
      if (depForms.length > 0 && packetType !== "joint-minor-eos") {
        add({
          id: `form-fp-on-earner`,
          severity: "info",
          category: "form-study",
          title: `Funds Provider / Dependent form on earning adult`,
          detail: `Applicant reads as ${applicantStatus.labels.join(" · ")}, while "${depForms.join(", ")}" is normally for minor, student, housewife, or unemployed applicants.`,
        });
      }
    }
  }

  // 3. Long Address check when Address Line 1 / Line 2 exist
  const hasLine2Col = colsToAudit.some((c) => /\b(address|adress)\s*line\s*2\b/i.test(c.header));
  const rawAddr = (extractedValues.present_address || "").trim();
  if (rawAddr.length > 52 && !hasLine2Col) {
    add({
      id: `addr-long-single`,
      severity: "info",
      category: "address",
      title: `Long address in single cell`,
      detail: `Present Address is ${rawAddr.length} characters and this sheet has no Address Line 2 column — Excel text wrap will handle display.`,
      fieldKey: "present_address",
      writtenValue: rawAddr,
    });
  }

  const humanReport = reasonLikeHumanBankOfficer(extractedValues, {
    packetType,
    activeFormSheetNames,
  });
  for (const t of humanReport.thoughts) {
    if (findings.some((f) => f.title === t.title)) continue;
    add({
      id: t.id,
      severity: t.severity,
      category: t.topic === "account-type" ? "form-study" : "value-role",
      title: t.title,
      detail: t.detail,
      fieldKey: t.fieldKey,
    });
  }

  const rank = { error: 0, warning: 1, info: 2 };
  const sorted = findings.sort((a, b) => rank[a.severity] - rank[b.severity]).slice(0, 14);
  const errCount = sorted.filter((f) => f.severity === "error").length;
  const warnCount = sorted.filter((f) => f.severity === "warning").length;

  let verdict = `Checked ${checkedCells} Excel ${checkedCells === 1 ? "cell" : "cells"} · ${linkedFormSheets} linked form ${linkedFormSheets === 1 ? "sheet" : "sheets"} protected read-only — no context errors found.`;
  if (errCount > 0) {
    verdict = `Mini Brain flagged ${errCount} ${errCount === 1 ? "error" : "errors"}${
      warnCount > 0 ? ` and ${warnCount} review ${warnCount === 1 ? "item" : "items"}` : ""
    } across ${checkedCells} Excel ${checkedCells === 1 ? "cell" : "cells"}.`;
  } else if (warnCount > 0) {
    verdict = `Mini Brain flagged ${warnCount} review ${warnCount === 1 ? "item" : "items"} across ${checkedCells} Excel ${checkedCells === 1 ? "cell" : "cells"}.`;
  }

  return {
    verdict,
    humanNarrative: humanReport.narrative,
    suggestedPacketType: humanReport.suggestedPacketType,
    checkedCells,
    linkedFormSheets,
    detectedPacketLabel: ACCOUNT_PACKET_LABELS[humanReport.suggestedPacketType],
    findings: sorted,
    auditedAt: new Date().toISOString(),
  };
}
