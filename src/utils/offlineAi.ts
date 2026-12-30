import type {
  AiAuditFinding,
  AiAuditResult,
  AiFieldSuggestion,
  AiMiniToolsConfig,
  BrainAuditMemory,
  CustomSynonymEntry,
  ExtractedFieldValue,
  LearnedRule,
  ParsedPdfDocument,
  SheetTemplate,
  WorkbookColumnInfo,
} from "../types";
import type { AccountPacketType } from "./accountPacketRules";
import { auditContextMisplacements } from "./contextExpert";
import { classifyApplicantStatus } from "./formContextReader";
import { reasonLikeHumanBankOfficer } from "./humanReasoningMind";
import {
  classifyValueEntity,
  CONFLICTING_TOKEN_PAIRS,
  DEFAULT_AI_TOOLS_CONFIG,
  explainFieldToLabel,
  suggestOcrDigitRepair,
} from "./semanticBrain";
import { normalizeForMatching } from "./urduText";
import { isPairAllowedForRule, parseFlexibleDate } from "./validation";

export interface OfflineAiReadItem {
  key: string;
  value: string;
  sourceLabel?: string;
  section?: string;
  page?: number;
  confidence: number;
  normX?: number;
  normY?: number;
  normW?: number;
  normH?: number;
  aiReason?: string;
}

export interface OfflineAiReadResponse {
  fields: OfflineAiReadItem[];
  summary: string;
}

// ---------- Compact local string similarity & shape helpers ----------

const MAX_TEXT_CACHE = 4000;
const normalizeTextCache = new Map<string, string>();
const charTrigramsCache = new Map<string, Set<string>>();

function normalizeText(s: string): string {
  const cached = normalizeTextCache.get(s);
  if (cached !== undefined) {
    normalizeTextCache.delete(s);
    normalizeTextCache.set(s, cached);
    return cached;
  }
  const res = normalizeForMatching(s)
    .toLowerCase()
    .replace(/[:?()\[\]{}/\\.,;_-]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (normalizeTextCache.size >= MAX_TEXT_CACHE) {
    const first = normalizeTextCache.keys().next().value;
    if (first !== undefined) normalizeTextCache.delete(first);
  }
  normalizeTextCache.set(s, res);
  return res;
}

function charTrigrams(s: string): Set<string> {
  const cached = charTrigramsCache.get(s);
  if (cached !== undefined) {
    charTrigramsCache.delete(s);
    charTrigramsCache.set(s, cached);
    return cached;
  }
  const padded = `  ${s}  `;
  const out = new Set<string>();
  for (let i = 0; i <= padded.length - 3; i++) {
    out.add(padded.slice(i, i + 3));
  }
  if (charTrigramsCache.size >= MAX_TEXT_CACHE) {
    const first = charTrigramsCache.keys().next().value;
    if (first !== undefined) charTrigramsCache.delete(first);
  }
  charTrigramsCache.set(s, out);
  return out;
}

function diceSimilarity(a: string, b: string): number {
  if (!a || !b) return 0;
  if (a === b) return 1;
  const setA = charTrigrams(a);
  const setB = charTrigrams(b);
  let hits = 0;
  for (const g of setA) {
    if (setB.has(g)) hits += 1;
  }
  return (2 * hits) / (setA.size + setB.size);
}

function levenshtein(a: string, b: string): number {
  if (a === b) return 0;
  if (!a.length) return b.length;
  if (!b.length) return a.length;
  if (Math.abs(a.length - b.length) > 6) return 99;
  const prev = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i++) {
    let currPrev = i;
    for (let j = 1; j <= b.length; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      const val = Math.min(prev[j] + 1, currPrev + 1, prev[j - 1] + cost);
      prev[j - 1] = currPrev;
      currPrev = val;
    }
    prev[b.length] = currPrev;
  }
  return prev[b.length];
}

function jaroWinkler(a: string, b: string): number {
  if (!a || !b) return 0;
  if (a === b) return 1;
  const maxDist = Math.max(0, Math.floor(Math.max(a.length, b.length) / 2) - 1);
  const aMatched = new Array<boolean>(a.length).fill(false);
  const bMatched = new Array<boolean>(b.length).fill(false);
  let matches = 0;
  for (let i = 0; i < a.length; i++) {
    const start = Math.max(0, i - maxDist);
    const end = Math.min(i + maxDist + 1, b.length);
    for (let j = start; j < end; j++) {
      if (bMatched[j] || a[i] !== b[j]) continue;
      aMatched[i] = true;
      bMatched[j] = true;
      matches += 1;
      break;
    }
  }
  if (matches === 0) return 0;
  let transpositions = 0;
  let k = 0;
  for (let i = 0; i < a.length; i++) {
    if (!aMatched[i]) continue;
    while (!bMatched[k]) k += 1;
    if (a[i] !== b[k]) transpositions += 1;
    k += 1;
  }
  const m = matches;
  const jaro = (m / a.length + m / b.length + (m - transpositions / 2) / m) / 3;
  let prefix = 0;
  for (let i = 0; i < Math.min(4, a.length, b.length); i++) {
    if (a[i] === b[i]) prefix += 1;
    else break;
  }
  return jaro + prefix * 0.1 * (1 - jaro);
}

function hasConflictingTokens(aWords: string[], bWords: string[]): boolean {
  const aSet = new Set(aWords);
  const bSet = new Set(bWords);
  for (const [groupA, groupB] of CONFLICTING_TOKEN_PAIRS) {
    const aHas1 = groupA.some((t) => aSet.has(t));
    const aHas2 = groupB.some((t) => aSet.has(t));
    const bHas1 = groupA.some((t) => bSet.has(t));
    const bHas2 = groupB.some((t) => bSet.has(t));
    if ((aHas1 && !aHas2 && bHas2 && !bHas1) || (aHas2 && !aHas1 && bHas1 && !bHas2)) {
      return true;
    }
  }
  return false;
}

function fuzzyScore(rawA: string, rawB: string): number {
  const a = normalizeText(rawA);
  const b = normalizeText(rawB);
  if (!a || !b) return 0;
  if (a === b) return 100;

  const aWords = a.split(" ").filter((w) => w.length >= 2);
  const bWords = b.split(" ").filter((w) => w.length >= 2);

  if (hasConflictingTokens(aWords, bWords)) {
    return 0;
  }

  // Never fuzzy-match two distinct short single-word acronyms (e.g. DOI vs DOB, DOE vs DOB, POB vs DOB)
  if (aWords.length === 1 && bWords.length === 1 && a.length <= 4 && b.length <= 4 && a !== b) {
    return 0;
  }

  if (a.includes(b) && b.length >= 4 && aWords.length <= 3 && bWords.length <= 3) return 88;
  if (b.includes(a) && a.length >= 4 && aWords.length <= 3 && bWords.length <= 3) return 82;

  let tokenOverlap = 0;
  let tokenJwSum = 0;
  if (aWords.length > 0 && bWords.length > 0) {
    let hits = 0;
    for (const w of aWords) {
      let bestTokJw = 0;
      for (const bw of bWords) {
        if (w === bw) {
          bestTokJw = 1;
          break;
        }
        if (w.length >= 3 && bw.length >= 3) {
          const tokJw = jaroWinkler(w, bw);
          if (tokJw > bestTokJw) bestTokJw = tokJw;
        }
      }
      if (bestTokJw >= 0.82) {
        hits += 1;
        tokenJwSum += bestTokJw;
      }
    }
    tokenOverlap = hits / Math.max(aWords.length, bWords.length);
  }

  const dice = diceSimilarity(a, b);
  const isMultiWordMismatch = aWords.length > 1 && bWords.length > 1 && tokenOverlap < 0.45;
  if (isMultiWordMismatch) {
    return Math.round(Math.max(dice * 78, tokenOverlap * 80));
  }

  const lev =
    Math.max(a.length, b.length) <= 24
      ? Math.max(0, 1 - levenshtein(a, b) / Math.max(a.length, b.length))
      : 0;
  const jw = jaroWinkler(a, b);
  const avgMatchedTokenScore =
    tokenOverlap >= 0.85 ? (tokenJwSum / Math.max(1, Math.max(aWords.length, bWords.length))) * 94 : 0;

  return Math.round(Math.max(dice * 90, tokenOverlap * 90, lev * 94, jw * 90, avgMatchedTokenScore));
}

// ---------- Compact banking knowledge base (Pakistan / Urdu / English) ----------

export const FIELD_ALIASES: Record<string, string[]> = {
  account_number: [
    "account number", "account no", "acct no", "acc no", "a c no", "ac no", "acc#", "a c#",
    "bank account", "acnt no", "account id", "اکاؤنٹ نمبر", "کھاتہ نمبر",
  ],
  iban: [
    "iban", "iban no", "iban number", "international bank account number", "pk iban", "آئی بین",
  ],
  cif_no: [
    "cif", "cif no", "cif number", "customer id", "cust id", "client id", "customer no", "سی آئی ایف",
  ],
  title_of_account: [
    "title of account", "account title", "act title", "a c title", "اکاؤنٹ ٹائٹل",
  ],
  name_as_per_cnic: [
    "name as per cnic", "customer name", "applicant name", "holder name", "account holder name",
    "full name", "client name", "name of applicant", "name of customer", "name", "نام",
  ],
  father_husband_name: [
    "father name", "father husband name", "f h name", "s o", "d o", "w o",
    "husband name", "guardian name", "parent name", "والد کا نام", "شوہر کا نام",
  ],
  mother_name: ["mother name", "mothers name", "maiden name", "والدہ کا نام"],
  identity_no: [
    "cnic", "cnic no", "cnic number", "cnic#", "nic", "nic no", "snic",
    "identity no", "identity number", "id card", "id no", "national id", "شناختی نمبر", "شناختی کارڈ",
  ],
  cnic_issue_date: ["cnic issue date", "cnic issue", "issue date", "date of issue", "issued on", "doi", "id issue", "اجراء کی تاریخ"],
  cnic_expiry_date: [
    "cnic expiry date", "cnic expiry", "cnic exp", "cnic valid upto", "cnic valid till", "cnic valid until",
    "cnic validity", "expiry date", "date of expiry", "valid till", "valid upto", "valid until", "validity",
    "exp date", "doe", "id exp", "میعاد ختم",
  ],
  date_of_birth: ["date of birth", "dob", "d.o.b", "birth date", "birthday", "تاریخ پیدائش"],
  place_of_birth: ["place of birth", "pob", "birth place", "birth city", "جائے پیدائش"],
  country_of_birth: ["country of birth", "birth country", "cob", "country (birth)", "place / country of birth", "ملک پیدائش"],
  mobile_no: [
    "mobile", "mobile no", "mobile number", "mob", "mob no", "mob#", "cell", "cell no",
    "phone", "phone no", "contact", "contact no", "contact no pakistan", "contact no (pakistan)", "tel", "telephone", "موبائل", "فون نمبر",
  ],
  alternate_mobile_no: [
    "other phone", "alternate phone", "alt phone", "alt mobile", "other mobile", "contact no (other)", "contact no other", "secondary phone",
  ],
  residence_phone: [
    "residence phone", "res phone", "home phone", "landline", "landline no", "ptcl", "tel res", "گھر کا نمبر",
  ],
  office_phone: [
    "office phone", "off phone", "work phone", "business phone", "tel off", "company phone", "دفتر کا نمبر",
  ],
  email_address: ["email", "e mail", "email address", "mail id", "ای میل"],
  present_address: [
    "present address", "current address", "res addr", "residential address",
    "mailing address", "correspondence address", "address", "موجودہ پتہ", "پتہ",
  ],
  present_address_1: [
    "address line 1", "present address line 1", "address 1", "present address 1",
  ],
  present_address_2: [
    "address line 2", "present address line 2", "address 2", "present address 2",
  ],
  present_city: ["present city", "current city", "city / state", "city state", "city", "شہر"],
  permanent_address: ["permanent address", "perm addr", "home address", "مستقل پتہ"],
  permanent_city: ["permanent city", "perm city"],
  gender: ["gender", "sex", "جنس"],
  religion: ["religion", "faith", "مذہب"],
  marital_status: ["marital status", "married", "civil status", "ازدواجی حیثیت"],
  nationality: ["nationality", "citizenship", "شہریت"],
  residence_status: ["residence status", "residency", "resident status", "رہائشی حیثیت"],
  country_of_residence: ["country of residence", "residence country", "country of stay", "residing country", "country of tax residence", "country of tax residency", "tax residence country", "tax residency country", "jurisdiction of residence", "crs country", "residential country", "رہائش کا ملک"],
  occupation: ["occupation", "occ", "profession", "job", "employment", "nature of business", "nature of customer's business", "پیشہ"],
  employer_name: ["employer name", "employer", "emp", "name of customer's business", "business name", "name of business", "company", "organization", "org", "آجر کا نام"],
  employer_group: ["employer group", "sector", "emp group"],
  employer_sub_group: ["employer sub group", "sub group"],
  employer_address: [
    "employer address", "office address", "work address", "workplace address",
    "business address", "bus address", "bus. address", "address of employer",
    "address of business", "shop address", "company address",
  ],
  business_address: [
    "business address", "bus address", "bus. address", "office address", "work address",
    "workplace address", "employer address", "company address", "shop address",
    "address of business", "address of employer", "کاروباری پتہ", "دفتر کا پتہ",
  ],
  consumer_segment: ["consumer segment", "segment", "cust segment"],
  department: ["department", "parent department", "dept", "محکمہ"],
  present_department: ["present dept / posting", "present dept", "present department", "place of posting", "posting"],
  employee_no: ["cmc / employee no", "employee no", "employee number", "cmc no", "cmc"],
  public_servant_bs_grade: ["public servant bs grade", "bs grade", "bps grade", "bps"],
  designation: ["designation", "desig", "rank", "post", "job title", "عہدہ"],
  monthly_income: [
    "monthly income", "income", "inc", "salary", "sal", "annual income", "estimated income",
    "expected monthly turnover", "expected monthly turnover pkr", "monthly turnover",
    "estimated monthly turnover", "projected monthly turnover", "anticipated monthly turnover", "monthly turnover amount",
    "expected monthly debit amount", "expected monthly debit", "expected monthly debit turnover",
    "monthly debit amount", "monthly debit", "expected debit amount", "expected debit",
    "expected monthly credit amount", "expected monthly credit", "expected monthly credit turnover",
    "monthly credit amount", "monthly credit", "expected credit amount", "expected credit",
    "آمدنی",
  ],
  account_type: ["account type", "account type / product choosen", "product choosen", "product chosen", "product", "product name", "type of account", "acc type", "اکاؤنٹ کی قسم"],
  currency: ["currency", "ccy", "curr", "کرنسی"],
  opening_date: ["opening date", "account opening date", "date op", "a c opening date", "date of opening", "acct opening date"],
  customer_type: ["customer type", "client type", "cust type"],
  zakat_exempted: ["zakat", "zkt", "zakat exempt", "zakat exempted", "cz 50", "cz50", "زکوٰۃ"],
  zakat_exemption_type: ["zakat exemption type", "zakat type", "exemption type"],
  purpose_of_account: ["purpose of account", "purpose", "acc purpose"],
  source_of_income: ["source of income", "source of funds", "income source"],
  expected_monthly_debit: ["expected monthly debit amount", "expected monthly debit", "expected monthly debit turnover", "monthly debit amount", "monthly debit", "expected debit amount", "debit turnover", "debit limit"],
  expected_monthly_credit: ["expected monthly credit amount", "expected monthly credit", "expected monthly credit turnover", "monthly credit amount", "monthly credit", "expected credit amount", "credit turnover", "credit limit"],
  next_of_kin_name: ["next of kin", "nok", "nok name", "nominee", "nominee name", "kin name"],
  next_of_kin_cnic: ["next of kin cnic", "nok cnic", "nominee cnic"],
  next_of_kin_relation: ["next of kin relation", "nok relation", "nok rel", "nominee relation", "rel", "relationship"],
  next_of_kin_contact: ["next of kin contact", "nok contact", "nok mobile", "nominee contact", "nominee mobile"],
  remitter_name: ["remitter name", "name of remitter", "sender name", "remitter"],
  remitter_cnic: ["remitter cnic", "cnic of remitter", "sender cnic", "remitter id"],
  remitter_address: ["remitter address", "address of remitter", "sender address", "remitter adress"],
  remitter_relationship: ["remitter relationship", "remitter relation", "relation with remitter", "relationship with remitter"],
  remitter_country: ["remitter country", "sender country", "country of remittance", "sending country"],
  remitter_contact: ["remitter contact", "remitter phone", "remitter mobile", "sender phone"],
  funds_provider_name: ["name of funds provider", "funds provider name", "fund provider name", "provider name", "funds provider"],
  funds_provider_cnic: ["cnic of funds provider", "funds provider cnic", "fund provider cnic", "provider cnic"],
  funds_provider_father_name: ["father name of funds provider", "funds provider father name", "provider father name"],
  funds_provider_address: ["address of funds provider", "adress of funds provider", "funds provider address", "provider address"],
  funds_provider_mobile: ["mobile of funds provider", "phone of funds provider", "funds provider mobile", "funds provider phone"],
  funds_provider_capacity: ["in capacity of", "capacity of funds provider", "provider capacity"],
  funds_provider_relation: ["relation with funds provider", "relationship with funds provider", "funds provider relation", "funds provider relationship"],
  funds_from: ["funds from", "fund from", "source of funds provider"],
  debit_card: ["debit card", "atm card", "atm", "card preference", "card type"],
  name_on_debit_card: ["name on debit card", "card name", "name on card"],
  cheque_book: ["cheque book", "check book", "chq book", "chq", "cheque book required"],
  fatca_status: ["fatca", "fatca status"],
  pep_exposed: ["pep", "pep exposed", "politically exposed"],
  branch_code: ["branch code", "br cd", "br code", "branch no", "branch number", "branch #", "br no", "برانچ کوڈ"],
  branch_name: ["branch name", "br name", "opening branch", "name of branch", "برانچ کا نام"],
  branch: ["branch", "برانچ"],
  opening_officer: ["opening officer", "account opening officer", "officer", "ao", "prepared by", "officer name"],
};

const COMMON_SPACING_FIXES: [RegExp, string][] = [
  [/\bTEHSI\s+L\b/gi, "TEHSIL"],
  [/\bDIST\s+T\b/gi, "DISTT"],
  [/\bSADIQA\s+BAD\b/gi, "SADIQABAD"],
  [/\bMOHAL\s+LAH\b/gi, "MOHALLAH"],
  [/\bPAKIS\s+TAN\b/gi, "PAKISTAN"],
  [/\bCHOW\s+K\b/gi, "CHOWK"],
  [/\bSTR\s+EET\b/gi, "STREET"],
  [/\bHOUS\s+E\b/gi, "HOUSE"],
  [/\bNUMB\s+ER\b/gi, "NUMBER"],
  [/\bACCO\s+UNT\b/gi, "ACCOUNT"],
  [/\bEMPL\s+OYEE\b/gi, "EMPLOYEE"],
  [/\bSALA\s+RY\b/gi, "SALARY"],
  [/\bINDIVI\s+DUAL\b/gi, "INDIVIDUAL"],
  [/\bGUAR\s+DIAN\b/gi, "GUARDIAN"],
  [/\bPEMA\s+NENT\b/gi, "PERMANENT"],
  [/\s{2,}/g, " "],
];

function applySpacingCleanup(raw: string): string {
  let out = raw;
  for (const [re, replacement] of COMMON_SPACING_FIXES) {
    out = out.replace(re, replacement);
  }
  return out.replace(/\s+,/g, ",").trim();
}

function detectValueShape(samples: string[]): { fieldKey: string; confidence: number } | null {
  const clean = samples.map((s) => s.trim()).filter(Boolean);
  if (clean.length === 0) return null;

  const hits = (re: RegExp) => clean.filter((s) => re.test(s)).length;

  if (hits(/^\d{5}-\d{7}-\d$/) > 0) return { fieldKey: "identity_no", confidence: 96 };
  if (hits(/^(?:\+92|0092|0)3\d{2}[-\s]?\d{7}$/) > 0) return { fieldKey: "mobile_no", confidence: 95 };
  if (hits(/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/) > 0) return { fieldKey: "email_address", confidence: 96 };
  if (hits(/^(PKR|USD|EUR|GBP|AED|SAR)$/i) > 0) return { fieldKey: "currency", confidence: 92 };
  if (hits(/^(male|female|other)$/i) > 0) return { fieldKey: "gender", confidence: 92 };
  if (hits(/^(single|married|divorced|widowed)$/i) > 0) return { fieldKey: "marital_status", confidence: 90 };
  if (hits(/^(muslim|christian|hindu|sikh|parsi|non[- ]?muslim)$/i) > 0) {
    return { fieldKey: "religion", confidence: 90 };
  }
  return null;
}

function scoreFieldForLabel(
  rawLabel: string,
  fieldKey: string,
  fieldLabel: string,
  anchors: string[],
  learnedAliases: string[] = [],
  customSynonyms: CustomSynonymEntry[] = [],
  matchingMode: AiMiniToolsConfig["matchingMode"] = "balanced"
): { score: number; reason: string } {
  const combinedAnchors = Array.from(
    new Set([
      ...anchors,
      ...learnedAliases,
      ...(FIELD_ALIASES[fieldKey] ?? []),
    ])
  );
  const sem = explainFieldToLabel(
    fieldKey,
    fieldLabel,
    combinedAnchors,
    rawLabel,
    customSynonyms,
    matchingMode
  );
  if (sem.score >= 64) {
    return { score: sem.score, reason: sem.reason };
  }

  // Backup token/fuzzy check against extended alias list
  let best = sem.score;
  let bestReason = sem.reason;
  const candidates = [fieldLabel, fieldKey.replace(/_/g, " "), ...combinedAnchors];
  for (const c of candidates) {
    const s = fuzzyScore(rawLabel, c);
    if (s > best) {
      best = s;
      bestReason = `Phrase match · "${rawLabel}" ↔ "${c}"`;
    }
    if (best === 100) break;
  }
  return { score: best, reason: bestReason };
}

function matchesValueType(value: string, fieldKey: string, fieldType: string): boolean {
  const v = value.trim();
  if (!v) return false;
  if (
    fieldKey === "identity_no" ||
    fieldKey === "next_of_kin_cnic" ||
    fieldKey === "funds_provider_cnic" ||
    fieldKey === "remitter_cnic"
  ) {
    return v.replace(/\D/g, "").length === 13;
  }
  if (fieldKey === "iban" || fieldKey === "excel_iban") {
    return /^[A-Z]{2}\d{2}[A-Z0-9]{11,30}$/i.test(v.replace(/\s+/g, ""));
  }
  if (
    fieldKey === "mobile_no" ||
    fieldKey === "alternate_mobile_no" ||
    fieldKey === "residence_phone" ||
    fieldKey === "office_phone" ||
    fieldKey === "next_of_kin_contact" ||
    fieldKey === "remitter_contact" ||
    fieldKey === "funds_provider_mobile"
  ) {
    const d = v.replace(/\D/g, "");
    return d.length >= 7 && d.length <= 15 && !/^\d{5}-\d{7}-\d$/.test(v);
  }
  if (fieldType === "email") return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(v);
  if (fieldType === "date") return Boolean(parseFlexibleDate(v));
  return true;
}

function contradictsFieldType(value: string, fieldKey: string, fieldType: string): boolean {
  const v = value.trim();
  if (!v) return true;
  if (fieldType === "date") return !parseFlexibleDate(v);
  if (fieldType === "email") return !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(v);
  if (fieldKey === "identity_no" || fieldKey === "next_of_kin_cnic" || fieldKey === "funds_provider_cnic" || fieldKey === "remitter_cnic") {
    return v.replace(/\D/g, "").length !== 13;
  }
  if (
    fieldKey === "mobile_no" ||
    fieldKey === "alternate_mobile_no" ||
    fieldKey === "residence_phone" ||
    fieldKey === "office_phone" ||
    fieldKey === "next_of_kin_contact" ||
    fieldKey === "remitter_contact" ||
    fieldKey === "funds_provider_mobile"
  ) {
    const d = v.replace(/\D/g, "");
    return d.length < 7 || d.length > 15 || /^\d{5}-\d{7}-\d$/.test(v);
  }
  if (fieldKey === "branch_code") {
    return !/\d/.test(v) || v.length > 16;
  }
  if (fieldKey === "branch_name") {
    return /^(?:br(?:anch)?\.?\s*[-:]?\s*)?\d{2,6}[A-Za-z]?$/i.test(v);
  }
  if (fieldKey === "gender") {
    return !/^(male|female|m|f|transgender|other|مرد|عورت)$/i.test(v);
  }
  if (fieldKey === "religion") {
    return /\d/.test(v) || v.length > 32;
  }
  if (fieldKey === "currency") {
    return !/^(PKR|USD|EUR|GBP|AED|SAR|JPY|CNY|CHF|CAD|AUD|KWD|QAR|BHD|OMR|RS\.?|PAK(?:ISTAN|I)?\s*RUPEES?|RUPEES?|US\s*DOLLARS?|EUROS?|POUNDS?|RIYALS?|DIRHAMS?|LOCAL|FOREIGN)(?:\s*[-/]\s*.+)?$/i.test(v);
  }
  if (fieldKey === "residence_status") {
    return /^(p\.?\s*o\.?|po\s*box|\d+)$/i.test(v);
  }
  if (fieldKey === "iban" || fieldKey === "excel_iban") {
    return !/^[A-Z]{2}\d{2}[A-Z0-9]{11,30}$/i.test(v.replace(/\s+/g, ""));
  }
  if (fieldKey === "account_number" || fieldKey === "cif_no") {
    const clean = v.replace(/\s+/g, "");
    if (/^[A-Z]{2}\d{2}[A-Z0-9]{11,30}$/i.test(clean)) return true;
    if (parseFlexibleDate(v) !== null) return true;
    if (/^\d{5}-\d{7}-\d$/.test(v)) return true;
    const digits = v.replace(/\D/g, "");
    if (digits.length < (fieldKey === "account_number" ? 4 : 3)) return true;
    return false;
  }
  if (
    fieldType === "text" &&
    !fieldKey.includes("date") &&
    !fieldKey.includes("no") &&
    !fieldKey.includes("code") &&
    !fieldKey.includes("id")
  ) {
    // Do not dump pure dates, CNICs, emails, or mobile numbers into applicant names/addresses/text fields
    if (parseFlexibleDate(v)) return true;
    if (/^\d{5}-\d{7}-\d$/.test(v)) return true;
    if (/^(?:\+92|0092|0)3\d{9}$/.test(v.replace(/[\s-]/g, ""))) return true;
    if (/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(v)) return true;
  }
  return false;
}

// ---------- 1. Offline AI Smart Re-Read (Digital & OCR Urdu/English PDFs) ----------

export function offlineSmartExtract(
  doc: ParsedPdfDocument,
  template: SheetTemplate,
  currentFields: ExtractedFieldValue[],
  learnedRules: LearnedRule[] = [],
  customSynonyms: CustomSynonymEntry[] = [],
  aiConfig: AiMiniToolsConfig = DEFAULT_AI_TOOLS_CONFIG
): OfflineAiReadResponse {
  const hasAnyContent =
    doc.hasTextLayer || doc.pairs.length > 0 || doc.lines.length > 0;
  if (!hasAnyContent) {
    return {
      fields: [],
      summary: "No digital text or OCR tokens found on this document.",
    };
  }

  const out: OfflineAiReadItem[] = [];
  const usedPairs = new Set<string>();
  const groundedBlankKeys = new Set<string>();
  const currentByKey = new Map(currentFields.map((f) => [f.key, f]));
  const tplLearnedByKey = new Map<string, string[]>();
  for (const r of learnedRules) {
    if (r.templateId !== template.id || !r.sourceLabel) continue;
    let list = tplLearnedByKey.get(r.fieldKey);
    if (!list) {
      list = [];
      tplLearnedByKey.set(r.fieldKey, list);
    }
    list.push(r.sourceLabel);
  }
  const mode = aiConfig?.matchingMode || "balanced";
  const minThreshold = mode === "strict" ? 84 : mode === "broad" ? 72 : 76;

  // Pre-index doc.pairs by normalized label & normalized value once for O(1) Pass 0 lookups
  const pairsByLabel = new Map<string, (typeof doc.pairs)[number][]>();
  const firstPairByValue = new Map<string, (typeof doc.pairs)[number]>();
  for (const pair of doc.pairs) {
    const nLab = normalizeText(pair.label);
    if (nLab) {
      let arr = pairsByLabel.get(nLab);
      if (!arr) {
        arr = [];
        pairsByLabel.set(nLab, arr);
      }
      arr.push(pair);
    }
    const valTrim = pair.value.trim();
    if (valTrim) {
      const nVal = normalizeText(valTrim);
      if (nVal && !firstPairByValue.has(nVal)) {
        firstPairByValue.set(nVal, pair);
      }
    }
  }

  // Pass 0: Reserve pairs already bound to existing extracted fields & detect genuinely blank cells in PDF
  for (const field of currentFields) {
    const curVal = field.value.trim();
    const curLabel = field.sourceLabel ? normalizeText(field.sourceLabel) : "";
    const labelCandidates = curLabel ? pairsByLabel.get(curLabel) : undefined;
    const exactLabelPair = labelCandidates
      ? labelCandidates.find(
          (pair) =>
            (!field.occurrence || pair.occurrence === field.occurrence) &&
            (!field.page || pair.page === field.page)
        ) || labelCandidates[0]
      : undefined;

    if (exactLabelPair) {
      usedPairs.add(exactLabelPair.id);
      if (!exactLabelPair.value.trim() && !curVal) {
        groundedBlankKeys.add(field.key);
      }
      continue;
    }

    if (curVal) {
      const matchedValPair = firstPairByValue.get(normalizeText(curVal));
      if (matchedValPair) {
        usedPairs.add(matchedValPair.id);
      }
    }
  }

  for (const rule of template.fields) {
    const existing = currentByKey.get(rule.key);
    if (existing && (existing.source === "manual" || existing.source === "learned") && existing.value.trim()) {
      continue;
    }

    const learnedAliases = tplLearnedByKey.get(rule.key) ?? [];
    const ruleSectionNorm = rule.sectionHint ? normalizeText(rule.sectionHint) : "";

    let hasExplicitBlankCell = groundedBlankKeys.has(rule.key);
    let bestPairScore = 0;
    let bestPairReason = "";
    let bestPair: (typeof doc.pairs)[number] | null = null;

    for (const pair of doc.pairs) {
      // Unified strict entity & label isolation guard (Customer vs Remitter vs Funds Provider vs NOK vs Undertaking vs Siblings)
      if (!isPairAllowedForRule(rule.key, pair.label, pair.value, pair.section, rule.label)) {
        continue;
      }

      const { score: labelScore, reason } = scoreFieldForLabel(
        pair.label,
        rule.key,
        rule.label,
        rule.anchors,
        learnedAliases,
        customSynonyms,
        mode
      );
      if (labelScore < minThreshold - 6) continue;

      if (!pair.value || !pair.value.trim()) {
        if (labelScore >= minThreshold && (!usedPairs.has(pair.id) || existing?.sourceLabel === pair.label)) {
          hasExplicitBlankCell = true;
        }
        continue;
      }

      if (usedPairs.has(pair.id)) continue;
      if (contradictsFieldType(pair.value, rule.key, rule.type)) continue;

      let score = labelScore;
      if (ruleSectionNorm && pair.section) {
        if (normalizeText(pair.section).includes(ruleSectionNorm)) {
          score += 12;
        } else {
          score -= 10;
        }
      }
      if (rule.occurrenceHint && pair.occurrence === rule.occurrenceHint) {
        score += 10;
      }
      if (matchesValueType(pair.value, rule.key, rule.type)) {
        score += 8;
      }

      if (score > bestPairScore) {
        bestPairScore = score;
        bestPair = pair;
        bestPairReason = reason;
      }
    }

    if (hasExplicitBlankCell && !existing?.value.trim()) {
      continue;
    }

    if (bestPair && bestPairScore >= minThreshold) {
      const cleanedVal =
        rule.type === "text" && rule.key.includes("address")
          ? applySpacingCleanup(bestPair.value)
          : bestPair.value.trim();

      const curVal = existing?.value.trim() ?? "";
      if (!curVal || (existing?.source === "mini-ai" && curVal !== cleanedVal)) {
        usedPairs.add(bestPair.id);
        const conf = Math.min(98, Math.max(70, Math.round(bestPairScore * 0.94)));
        out.push({
          key: rule.key,
          value: cleanedVal,
          sourceLabel: bestPair.label,
          section: bestPair.section,
          page: bestPair.page,
          confidence: conf,
          normX: bestPair.normX,
          normY: bestPair.normY,
          normW: bestPair.normW,
          normH: bestPair.normH,
          aiReason: bestPairReason
            ? `${bestPairReason} · p.${bestPair.page} · ${conf}%`
            : `Semantic match · "${bestPair.label}" · p.${bestPair.page}`,
        });
      }
      continue;
    }

    // Strict fallback shape scan only for unambiguous email format
    if (!existing?.value.trim() && !hasExplicitBlankCell) {
      let shapeMatch: { text: string; page: number; lineText: string } | null = null;
      if (rule.key === "email_address") {
        for (const line of doc.lines) {
          const m = line.text.match(/\b[^\s@]+@[^\s@]+\.[^\s@]{2,}\b/);
          if (m && !/(?:complaints?|helpdesk|support|info|noreply|no-reply|customercare|feedback|careers?|service|hr|alert|nbp\.com\.pk|hbl\.com|ubldigital\.com|mcb\.com\.pk|abl\.com|meezanbank\.com|bankalfalah\.com)/i.test(m[0])) {
            shapeMatch = { text: m[0], page: line.page, lineText: line.text };
            break;
          }
        }
      }

      if (shapeMatch) {
        out.push({
          key: rule.key,
          value: shapeMatch.text,
          page: shapeMatch.page,
          confidence: 86,
          aiReason: `Format detected on p.${shapeMatch.page} · 86%`,
        });
      }
    }
  }

  return {
    fields: out,
    summary:
      out.length > 0
        ? `Offline Semantic AI matched ${out.length} field${out.length === 1 ? "" : "s"} (blank cells kept blank).`
        : "All extractable fields already look up to date.",
  };
}

/**
 * Context Value Rescue ("Deep Rescue"): hunts unconsumed PDF boxes/lines when
 * target fields are still missing without overwriting explicitly blank form labels.
 * Returns preview suggestions only so operator retains full 1-click control.
 */
export function runValueContextRescue(
  doc: ParsedPdfDocument,
  currentFields: ExtractedFieldValue[],
  template: SheetTemplate,
  customSynonyms: CustomSynonymEntry[] = [],
  aiConfig: AiMiniToolsConfig = DEFAULT_AI_TOOLS_CONFIG
): Record<string, AiFieldSuggestion> {
  const suggestions: Record<string, AiFieldSuggestion> = {};
  const usedValues = new Set(
    currentFields
      .map((f) => normalizeText(f.value))
      .filter((v) => v.length >= 2)
  );
  const usedLabels = new Set(
    currentFields
      .map((f) => (f.sourceLabel ? normalizeText(f.sourceLabel) : ""))
      .filter(Boolean)
  );

  const NEVER_RESCUE_KEYS = new Set([
    "next_of_kin_name",
    "next_of_kin_cnic",
    "next_of_kin_relation",
    "next_of_kin_contact",
    "employer_name",
    "designation",
    "remitter_name",
    "remitter_cnic",
    "remitter_address",
    "remitter_relationship",
    "remitter_country",
    "remitter_contact",
    "funds_provider_name",
    "funds_provider_cnic",
    "funds_provider_father_name",
    "funds_provider_address",
    "funds_provider_mobile",
    "funds_provider_capacity",
    "funds_from",
  ]);

  const ruleByKey = new Map(template.fields.map((r) => [r.key, r]));

  for (const field of currentFields) {
    // Only rescue truly missing fields that were NOT grounded as blank cells on the PDF
    if (field.value.trim() || field.sourceLabel) continue;
    // Strict blank preservation: never guess Next of Kin, Remitter, Funds Provider, Employer Name, or Designation when absent
    if (NEVER_RESCUE_KEYS.has(field.key)) continue;
    const rule = ruleByKey.get(field.key);
    if (!rule) continue;
    if (/^(remitter_|remittance_|funds_provider_|funds_from$)/.test(rule.key)) continue;

    // 1. Check unconsumed Key-Value pairs with broad semantic/entity similarity
    let bestCandidate: {
      val: string;
      reason: string;
      sourceLabel?: string;
      page: number;
      normX?: number;
      normY?: number;
      normW?: number;
      normH?: number;
      score: number;
    } | null = null;

    for (const pair of doc.pairs) {
      if (!pair.value.trim()) continue;
      if (!isPairAllowedForRule(rule.key, pair.label, pair.value, pair.section, rule.label)) {
        continue;
      }
      if (usedValues.has(normalizeText(pair.value))) continue;
      if (usedLabels.has(normalizeText(pair.label))) continue;
      if (contradictsFieldType(pair.value, rule.key, rule.type)) continue;

      const { score: labelScore, reason } = scoreFieldForLabel(
        pair.label,
        rule.key,
        rule.label,
        rule.anchors,
        [],
        customSynonyms,
        "broad"
      );
      const entity = classifyValueEntity(pair.value);
      let entityBonus = 0;
      if ((rule.key.includes("cnic") || rule.key.includes("identity")) && entity === "cnic") entityBonus = 22;
      else if (rule.type === "phone" && entity === "mobile") entityBonus = 20;
      else if (rule.key.includes("city") && entity === "city") entityBonus = 22;
      else if (rule.key === "occupation" && entity === "occupation") entityBonus = 20;
      else if (rule.type === "email" && entity === "email") entityBonus = 25;

      const total = labelScore + entityBonus;
      if (total >= 68 && (!bestCandidate || total > bestCandidate.score)) {
        bestCandidate = {
          val: pair.value.trim(),
          reason:
            reason ||
            `Context rescue · PDF box "${pair.label}" matches ${entity !== "unknown" ? entity : rule.label}`,
          sourceLabel: pair.label,
          page: pair.page,
          normX: pair.normX,
          normY: pair.normY,
          normW: pair.normW,
          normH: pair.normH,
          score: total,
        };
      }
    }

    // 2. Fallback: look at raw lines for unmistakable gazetteer/entity values if still unfound
    if (!bestCandidate && aiConfig.valueContextRescue) {
      for (const line of doc.lines) {
        const cleanLine = line.text.trim();
        if (!cleanLine || cleanLine.length > 80) continue;
        if (usedValues.has(normalizeText(cleanLine))) continue;
        const entity = classifyValueEntity(cleanLine);

        const matchesCity = rule.key.includes("city") && entity === "city";
        const matchesOcc = rule.key === "occupation" && entity === "occupation";
        if (matchesCity || matchesOcc) {
          bestCandidate = {
            val: cleanLine,
            reason: `Gazetteer rescue · recognized ${entity} "${cleanLine}" on p.${line.page}`,
            page: line.page,
            score: 72,
          };
          break;
        }
      }
    }

    if (bestCandidate) {
      suggestions[field.key] = {
        suggestedValue: bestCandidate.val,
        reason: bestCandidate.reason,
        kind: "context-rescue",
        sourceLabel: bestCandidate.sourceLabel,
        page: bestCandidate.page,
        normX: bestCandidate.normX,
        normY: bestCandidate.normY,
        normW: bestCandidate.normW,
        normH: bestCandidate.normH,
      };
    }
  }

  return suggestions;
}

/**
 * Generates non-destructive inline preview fix hints (OCR glyph repairs,
 * spacing cleanup, CNIC dash normalization) without mutating extracted values automatically.
 */
export function enrichPreviewSuggestions(
  doc: ParsedPdfDocument,
  fields: ExtractedFieldValue[],
  template: SheetTemplate,
  customSynonyms: CustomSynonymEntry[] = [],
  aiConfig: AiMiniToolsConfig = DEFAULT_AI_TOOLS_CONFIG
): ExtractedFieldValue[] {
  const rescueMap = aiConfig.valueContextRescue
    ? runValueContextRescue(doc, fields, template, customSynonyms, aiConfig)
    : {};

  return fields.map((f) => {
    if (f.aiSuggestion) return f;

    if (f.value.trim()) {
      if (aiConfig.ocrDigitRepair) {
        const repaired = suggestOcrDigitRepair(f.value, f.key, f.type);
        if (repaired) {
          return {
            ...f,
            aiSuggestion: {
              suggestedValue: repaired.repaired,
              reason: repaired.reason,
              kind: "ocr-repair",
            },
          };
        }
      }

      if (f.type === "text" && f.value.length >= 4) {
        const cleaned = applySpacingCleanup(f.value);
        if (cleaned !== f.value.trim()) {
          return {
            ...f,
            aiSuggestion: {
              suggestedValue: cleaned,
              reason: `Fix broken PDF spacing → "${cleaned}"`,
              kind: "format",
            },
          };
        }
      }
      return f;
    }

    const rescued = rescueMap[f.key];
    if (rescued) {
      return {
        ...f,
        aiSuggestion: rescued,
      };
    }

    return f;
  });
}

// ---------- 2. Offline AI Checker Officer (Semantic Audit, 100% Local) ----------

export function offlineAuditRecord(
  _templateName: string,
  values: Record<string, string>,
  opts?: { packetType?: AccountPacketType; memory?: BrainAuditMemory }
): AiAuditResult {
  const findings: AiAuditFinding[] = [
    ...auditContextMisplacements(values, opts),
  ];
  const val = (k: string) => (values[k] ?? "").trim();

  const title = val("title_of_account") || val("name_as_per_cnic");
  const cnic = val("identity_no");
  const cnicDigits = cnic.replace(/\D/g, "");
  const mobile = val("mobile_no");
  const debitName = val("name_on_debit_card");
  const religion = val("religion").toLowerCase();
  const zakatExempt = val("zakat_exempted").toLowerCase();
  const pep = val("pep_exposed").toLowerCase();
  const dob = parseFlexibleDate(val("date_of_birth"));
  const issueDt = parseFlexibleDate(val("cnic_issue_date"));
  const expiryDt = parseFlexibleDate(val("cnic_expiry_date"));

  // Note: Gender is NEVER inferred or suggested from CNIC digits or names.
  // It is taken strictly from an explicit Gender/Sex value in the PDF scan; otherwise left blank.

  // C. PDF spacing / OCR typos across addresses & text fields
  for (const [k, raw] of Object.entries(values)) {
    if (!raw || raw.length < 4) continue;
    const cleaned = applySpacingCleanup(raw);
    if (cleaned !== raw.trim()) {
      findings.push({
        fieldKey: k,
        severity: "warning",
        title: "Spacing typo detected",
        detail: `Broken PDF word spacing found: "${raw.trim().slice(0, 48)}".`,
        suggestedValue: cleaned,
      });
      if (findings.length >= 8) break;
    }
  }

  // D. CNIC bare digits -> suggest dashed format
  if (cnic && cnicDigits.length === 13 && !/^\d{5}-\d{7}-\d$/.test(cnic)) {
    const formatted = `${cnicDigits.slice(0, 5)}-${cnicDigits.slice(5, 12)}-${cnicDigits.slice(12)}`;
    findings.push({
      fieldKey: "identity_no",
      severity: "warning",
      title: "CNIC missing dashes",
      detail: `Standard NADRA format uses dashes (${formatted}).`,
      suggestedValue: formatted,
    });
  }

  // E. Mobile +92 / 0092 / spaces -> clean 03XX format
  if (mobile) {
    let cleanedMob = mobile.replace(/[\s\-()]/g, "");
    if (cleanedMob.startsWith("+92")) cleanedMob = `0${cleanedMob.slice(3)}`;
    else if (cleanedMob.startsWith("0092")) cleanedMob = `0${cleanedMob.slice(4)}`;
    if (cleanedMob !== mobile && /^03\d{9}$/.test(cleanedMob)) {
      findings.push({
        fieldKey: "mobile_no",
        severity: "info",
        title: "Normalize mobile format",
        detail: `Convert "${mobile}" to standard 11-digit local format.`,
        suggestedValue: cleanedMob,
      });
    }
  }

  // F. Debit card name vs Account Title
  if (title && debitName && normalizeText(title) !== normalizeText(debitName)) {
    findings.push({
      fieldKey: "name_on_debit_card",
      severity: "warning",
      title: "Debit card name differs",
      detail: `Card name "${debitName}" differs from Account Title "${title}".`,
      suggestedValue: title,
    });
  }

  // H. CNIC expiry vs issue & DOB age
  if (issueDt && expiryDt && expiryDt <= issueDt) {
    findings.push({
      fieldKey: "cnic_expiry_date",
      severity: "error",
      title: "Invalid CNIC expiry date",
      detail: "Expiry Date must be later than Issue Date.",
      suggestedValue: "",
    });
  }

  const statusProfile = classifyApplicantStatus(values);
  if (dob && statusProfile.isMinor && statusProfile.ageYears !== null) {
    findings.push({
      fieldKey: "date_of_birth",
      severity: "warning",
      title: "Minor applicant detected",
      detail: `Applicant is ${statusProfile.ageYears} years old — confirm guardian/Funds Provider details and Joint Minor / Dependent (E/S) packet.`,
      suggestedValue: "",
    });
  }

  // Unemployed / Student / Housewife / Minor -> verify separate major Funds Provider info
  if (statusProfile.needsFundsProvider) {
    const fpName = val("funds_provider_name");
    const fpCnic = val("funds_provider_cnic");
    const fpCnicDigits = fpCnic.replace(/\D/g, "");
    const custNameNorm = normalizeText(val("name_as_per_cnic") || title);

    if (!fpName || !fpCnic) {
      const missing: string[] = [];
      if (!fpName) missing.push("Name");
      if (!fpCnic) missing.push("CNIC");
      findings.push({
        fieldKey: !fpName ? "funds_provider_name" : "funds_provider_cnic",
        severity: "warning",
        title: "Dependent needs Funds Provider info",
        detail: `Applicant reads as ${statusProfile.labels.join(" · ")}. Missing Funds Provider ${missing.join(" & ")} (major earning parent, spouse, or guardian).`,
        suggestedValue: "",
      });
    } else {
      if (custNameNorm && normalizeText(fpName) === custNameNorm) {
        findings.push({
          fieldKey: "funds_provider_name",
          severity: "error",
          title: "Funds Provider matches Customer Name",
          detail: `"${fpName}" is identical to the dependent applicant's name — enter the person actually providing funds.`,
          suggestedValue: "",
          action: "clear",
        });
      }
      if (cnicDigits.length === 13 && fpCnicDigits === cnicDigits) {
        findings.push({
          fieldKey: "funds_provider_cnic",
          severity: "error",
          title: "Funds Provider CNIC matches Customer CNIC",
          detail: `CNIC "${fpCnic}" belongs to the applicant, not the Funds Provider.`,
          suggestedValue: "",
          action: "clear",
        });
      }
    }
  } else if (statusProfile.isIndependentEarner) {
    const fpFrom = val("funds_from");
    if (fpFrom && /\b(father|husband|mother|brother|guardian|family|spouse)\b/i.test(fpFrom)) {
      findings.push({
        fieldKey: "funds_from",
        severity: "info",
        title: "Verify Funds Source (Employed Applicant)",
        detail: `Applicant appears employed/earning (${val("occupation") || val("source_of_income")}), while "Funds From" reads "${fpFrom}". Confirm if funds are from customer self or an external provider.`,
        suggestedValue: "",
      });
    }
  }

  // I. PEP / Zakat compliance hint
  if (pep && !pep.includes("not") && pep !== "no" && pep !== "n/a") {
    findings.push({
      fieldKey: "pep_exposed",
      severity: "warning",
      title: "PEP / Enhanced Due Diligence",
      detail: `PEP status is "${val("pep_exposed")}". Ensure senior management approval is attached.`,
      suggestedValue: "",
    });
  }

  if (religion && !religion.includes("muslim") && zakatExempt === "no") {
    findings.push({
      fieldKey: "zakat_exempted",
      severity: "warning",
      title: "Review Zakat exemption",
      detail: `Religion is "${val("religion")}" while Zakat Exempted is "No". Confirm applicant preference.`,
      suggestedValue: "",
    });
  }

  const humanReport = reasonLikeHumanBankOfficer(values, {
    packetType: opts?.packetType,
  });
  for (const t of humanReport.thoughts) {
    if (findings.some((f) => f.title === t.title)) continue;
    findings.push({
      fieldKey: t.fieldKey || "",
      severity: t.severity,
      title: t.title,
      detail: t.detail,
      suggestedValue: t.suggestion || "",
      action: t.suggestion ? "replace" : undefined,
    });
  }

  // Keep top 12 highest-priority findings (errors -> warnings -> info)
  const rank = { error: 0, warning: 1, info: 2 };
  const sorted = findings.sort((a, b) => rank[a.severity] - rank[b.severity]).slice(0, 12);

  const errCount = sorted.filter((f) => f.severity === "error").length;
  const warnCount = sorted.filter((f) => f.severity === "warning").length;

  let verdict = "Looks clean — no context or data discrepancies found by offline Mini Brain.";
  if (errCount > 0) {
    verdict = `Found ${errCount} critical ${errCount === 1 ? "issue" : "issues"}${
      warnCount > 0 ? ` and ${warnCount} review item${warnCount === 1 ? "" : "s"}` : ""
    } to check before filling Excel.`;
  } else if (warnCount > 0) {
    verdict = `Found ${warnCount} item${warnCount === 1 ? "" : "s"} worth a quick human review before filling Excel.`;
  }

  return {
    verdict,
    humanNarrative: humanReport.narrative,
    suggestedPacketType: humanReport.suggestedPacketType,
    findings: sorted,
  };
}

// ---------- 3. Offline AI Smart Workbook Column Mapper ----------

export function offlineSmartMapWorkbook(
  columns: WorkbookColumnInfo[],
  template: SheetTemplate,
  learnedRules: LearnedRule[] = [],
  customSynonyms: CustomSynonymEntry[] = []
): { letter: string; fieldKey: string; confidence: number }[] {
  const results: { letter: string; fieldKey: string; confidence: number }[] = [];
  const tplLearnedByKey = new Map<string, string[]>();
  for (const r of learnedRules) {
    if (r.templateId !== template.id || !r.sourceLabel) continue;
    let list = tplLearnedByKey.get(r.fieldKey);
    if (!list) {
      list = [];
      tplLearnedByKey.set(r.fieldKey, list);
    }
    list.push(r.sourceLabel);
  }
  const validFieldKeys = new Set(template.fields.map((f) => f.key));

  for (const col of columns) {
    if (col.isFormulaColumn) continue;

    let bestKey = "";
    let bestScore = 0;

    const normHdr = normalizeForMatching(col.header).toLowerCase();
    const isHdrAllowedForKey = (fk: string): boolean => {
      if (/\b(branch|br\.?)\s*(code|cd|no\.?|number|#)\b/i.test(normHdr) && !/\bname\b/i.test(normHdr)) {
        return fk === "branch_code";
      }
      if (/\b(branch|br\.?)\s*name\b|\bopening\s+branch\b/i.test(normHdr) && !/\b(code|cd)\b/i.test(normHdr)) {
        return fk === "branch_name" || fk === "branch";
      }
      if (/^(branch|br\.?)$/i.test(normHdr)) {
        return fk === "branch" || fk === "branch_name";
      }
      if (
        /\b(account\s+opening\s+date|opening\s+date|date\s+of\s+(account\s+)?opening|a\/?c\s+opening\s+date|opened\s+(on|date))\b/i.test(
          normHdr
        )
      ) {
        return fk === "opening_date";
      }
      if (/\b(title\s+of\s+(the\s+)?account|account\s+title|a\/?c\s+title|act\s+title)\b/i.test(normHdr)) {
        return fk === "title_of_account";
      }
      if (fk === "title_of_account" && /\b(opening|opened|date|dated|branch|number|no\.?)\b/i.test(normHdr)) {
        return false;
      }
      if (fk === "opening_date" && /\b(title|name|branch|number|no\.?|dob|birth|issue|expiry)\b/i.test(normHdr)) {
        return false;
      }
      if (fk === "branch_code" && /\bname\b/i.test(normHdr) && !/\b(code|cd)\b/i.test(normHdr)) {
        return false;
      }
      if (fk === "branch_name" && /\b(code|cd)\b/i.test(normHdr) && !/\bname\b/i.test(normHdr)) {
        return false;
      }
      if (
        /\b(business|office|employer|work|workplace|company|firm|shop)\b/i.test(normHdr) &&
        /\b(address|adress|addr)\b/i.test(normHdr) &&
        (fk === "present_address" || fk === "permanent_address")
      ) {
        return false;
      }
      if (
        /\b(present|residential|current|mailing|permanent|home|native)\b/i.test(normHdr) &&
        /\b(address|adress|addr)\b/i.test(normHdr) &&
        (fk === "business_address" || fk === "employer_address")
      ) {
        return false;
      }
      return true;
    };

    for (const field of template.fields) {
      if (!isHdrAllowedForKey(field.key)) continue;
      const learnedAliases = tplLearnedByKey.get(field.key) ?? [];
      const { score } = scoreFieldForLabel(
        col.header,
        field.key,
        field.label,
        field.anchors,
        learnedAliases,
        customSynonyms,
        "balanced"
      );
      if (score > bestScore) {
        bestScore = score;
        bestKey = field.key;
      }
    }

    // Use actual Excel cell examples when header is cryptic (e.g. "Col 4", "Ref", "Code")
    const shapeHit = detectValueShape(col.sampleValues);
    if (
      shapeHit &&
      validFieldKeys.has(shapeHit.fieldKey) &&
      isHdrAllowedForKey(shapeHit.fieldKey)
    ) {
      if (bestScore < 72 || shapeHit.confidence >= bestScore + 8) {
        bestKey = shapeHit.fieldKey;
        bestScore = shapeHit.confidence;
      }
    }

    if (bestKey && bestScore >= 64) {
      results.push({
        letter: col.letter,
        fieldKey: bestKey,
        confidence: Math.min(99, bestScore),
      });
    }
  }

  return results;
}
