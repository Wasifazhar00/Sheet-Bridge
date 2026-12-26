import type {
  AiAuditFinding,
  AiAuditResult,
  AiFieldSuggestion,
  AiMiniToolsConfig,
  CustomSynonymEntry,
  ExtractedFieldValue,
  LearnedRule,
  ParsedPdfDocument,
  SheetTemplate,
  WorkbookColumnInfo,
} from "../types";
import {
  classifyValueEntity,
  DEFAULT_AI_TOOLS_CONFIG,
  explainFieldToLabel,
  suggestOcrDigitRepair,
} from "./semanticBrain";
import { normalizeForMatching } from "./urduText";
import { isValidIbanMod97 } from "./validation";

export interface OfflineAiReadItem {
  key: string;
  value: string;
  sourceLabel?: string;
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

const CONFLICTING_TOKEN_PAIRS: [string[], string[]][] = [
  [["title", "titl"], ["no", "num", "number", "nmbr"]],
  [["name"], ["cnic", "nic", "no", "number"]],
  [["present", "current"], ["permanent", "perm"]],
  [["city"], ["identity", "cnic", "address"]],
  [["issue", "issued"], ["expiry", "expired", "exp"]],
  [["debit"], ["credit"]],
  [["father", "husband"], ["mother"]],
  [["applicant", "customer", "holder"], ["kin", "nominee", "nok"]],
  [["opening"], ["birth", "dob"]],
  [["email"], ["address", "residential", "permanent"]],
  [["residence", "residency", "resident", "residential"], ["country", "nationality", "citizenship"]],
  [["cnic", "nic", "snic", "nicop", "identity"], ["gender", "sex", "marital", "religion"]],
  [["signature", "sign", "thumb", "stamp", "witness"], ["account", "title", "name", "type", "branch", "iban", "cnic"]],
];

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
    "iban", "iban no", "iban number", "international bank account number", "بین الاقوامی اکاؤنٹ نمبر",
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
  cnic_issue_date: ["cnic issue date", "issue date", "date of issue", "issued on", "اجراء کی تاریخ"],
  cnic_expiry_date: ["cnic expiry date", "expiry date", "date of expiry", "valid till", "valid upto", "exp date", "میعاد ختم"],
  date_of_birth: ["date of birth", "dob", "birth date", "birthday", "تاریخ پیدائش"],
  place_of_birth: ["place of birth", "pob", "birth place", "جائے پیدائش"],
  mobile_no: [
    "mobile", "mobile no", "mobile number", "mob", "mob no", "mob#", "cell", "cell no",
    "phone", "phone no", "contact", "contact no", "tel", "telephone", "موبائل", "فون نمبر",
  ],
  email_address: ["email", "e mail", "email address", "mail id", "ای میل"],
  present_address: [
    "present address", "current address", "res addr", "residential address",
    "mailing address", "correspondence address", "address", "موجودہ پتہ", "پتہ",
  ],
  present_city: ["present city", "current city", "city", "شہر"],
  permanent_address: ["permanent address", "perm addr", "home address", "مستقل پتہ"],
  permanent_city: ["permanent city", "perm city"],
  gender: ["gender", "sex", "جنس"],
  religion: ["religion", "faith", "مذہب"],
  marital_status: ["marital status", "married", "civil status", "ازدواجی حیثیت"],
  nationality: ["nationality", "citizenship", "شہریت"],
  residence_status: ["residence status", "residency", "resident status", "رہائشی حیثیت"],
  occupation: ["occupation", "occ", "profession", "job", "employment", "پیشہ"],
  employer_name: ["employer name", "employer", "emp", "company", "organization", "org", "آجر کا نام"],
  employer_group: ["employer group", "sector", "emp group"],
  employer_sub_group: ["employer sub group", "sub group"],
  employer_address: ["employer address", "office address", "work address"],
  consumer_segment: ["consumer segment", "segment", "cust segment"],
  department: ["department", "dept", "محکمہ"],
  designation: ["designation", "desig", "rank", "post", "job title", "عہدہ"],
  monthly_income: ["monthly income", "income", "inc", "salary", "sal", "annual income", "estimated income", "آمدنی"],
  account_type: ["account type", "product", "product name", "type of account", "acc type", "اکاؤنٹ کی قسم"],
  currency: ["currency", "ccy", "curr", "کرنسی"],
  opening_date: ["opening date", "account opening date", "date op", "a c opening date", "date", "تاریخ"],
  customer_type: ["customer type", "client type", "cust type"],
  zakat_exempted: ["zakat", "zkt", "zakat exempt", "zakat exempted", "cz 50", "cz50", "زکوٰۃ"],
  zakat_exemption_type: ["zakat exemption type", "zakat type", "exemption type"],
  purpose_of_account: ["purpose of account", "purpose", "acc purpose"],
  source_of_income: ["source of income", "source of funds", "income source"],
  expected_monthly_debit: ["expected monthly debit", "monthly debit", "debit limit"],
  expected_monthly_credit: ["expected monthly credit", "monthly credit", "credit limit"],
  next_of_kin_name: ["next of kin", "nok", "nok name", "nominee", "nominee name", "kin name"],
  next_of_kin_cnic: ["next of kin cnic", "nok cnic", "nominee cnic"],
  next_of_kin_relation: ["next of kin relation", "nok relation", "nok rel", "nominee relation", "rel", "relationship"],
  next_of_kin_contact: ["next of kin contact", "nok contact", "nok mobile", "nominee contact", "nominee mobile"],
  debit_card: ["debit card", "atm card", "atm", "card preference", "card type"],
  name_on_debit_card: ["name on debit card", "card name", "name on card"],
  cheque_book: ["cheque book", "check book", "chq book", "chq", "cheque book required"],
  fatca_status: ["fatca", "fatca status"],
  pep_exposed: ["pep", "pep exposed", "politically exposed"],
  branch: ["branch", "branch name", "branch code", "br cd", "br code", "br name", "برانچ"],
  opening_officer: ["opening officer", "account opening officer", "officer", "ao", "prepared by", "officer name"],
};

const PK_BANK_CODES: Record<string, string> = {
  NBPA: "National Bank of Pakistan (NBP)",
  HABB: "Habib Bank Limited (HBL)",
  MUCB: "MCB Bank",
  UNIL: "United Bank Limited (UBL)",
  MEZN: "Meezan Bank",
  ALFH: "Bank Alfalah",
  ABPA: "Allied Bank Limited (ABL)",
  BAHL: "Bank Al Habib",
  FAYS: "Faysal Bank",
  JSBL: "JS Bank",
  BKIP: "BankIslami",
  ASCM: "Askari Bank",
  SCBL: "Standard Chartered Pakistan",
  SIND: "Sindh Bank",
  SAUD: "Silkbank",
  SUMB: "Summit Bank",
  SONE: "Soneri Bank",
  MCIB: "MCB Islamic",
  BOKH: "Bank of Khyber",
  BPUN: "Bank of Punjab (BOP)",
  NAYA: "NayaPay",
  SADA: "SadaPay",
  TMFB: "Easypaisa / Telenor Microfinance",
  JCMA: "JazzCash / Mobilink Microfinance",
};

const MALE_NAMES = new Set([
  "muhammad", "mohammad", "mohammed", "m", "md", "ahmad", "ahmed", "ali", "fahad", "raza",
  "usman", "umar", "omer", "hassan", "hussain", "bilal", "zain", "saad", "kamran", "asad",
  "tariq", "imran", "hamza", "zeeshan", "salman", "faisal", "kashif", "rizwan", "adnan",
  "naeem", "irfan", "waqas", "arslan", "hamza", "danish", "babar", "shahid", "nadeem",
  "zubair", "javed", "rashid", "khalid", "sohail", "ahsan", "yasir", "farhan", "abbas",
  "afzaal", "afzal", "akram", "aslam", "anwar", "arif", "asif", "atif", "awais", "ayub",
  "farooq", "ghafoor", "ghulam", "habib", "haider", "hanif", "haris", "haroon", "iqbal",
  "ismail", "jibran", "junaid", "kaleem", "karim", "khurram", "liaquat", "majid", "malik",
  "mansoor", "masood", "mazhar", "mubarak", "mudassar", "murtaza", "mustafa", "nabeel",
  "nasir", "naveed", "noman", "owais", "pervez", "qasim", "raheel", "rameez", "rehan",
  "saeed", "sajid", "salahuddin", "sami", "saqib", "sarmad", "sarfaraz", "shafiq", "shahbaz",
  "shahnawaz", "shakeel", "shoaib", "siddique", "sikandar", "suleman", "tahir", "taimoor",
  "talha", "tanveer", "tayyab", "toqeer", "umair", "uzair", "wajahat", "waleed", "waqar",
  "waseem", "yousaf", "yusuf", "zafar", "zaheer", "zahid", "zakir", "zeeshan", "zohaib",
  "abdullah", "abdur", "abdul", "ibrahim", "yaseen", "yasin", "ijaz", "amin", "ameen",
]);

const FEMALE_NAMES = new Set([
  "ayesha", "aisha", "fatima", "zainab", "maryam", "mariam", "sana", "hina", "amna", "amina",
  "sidra", "kiran", "sadia", "nadia", "rabia", "sobia", "shakeela", "farah", "uzma", "shazia",
  "asia", "nazia", "bushra", "tehmina", "zara", "maham", "iqra", "hira", "anum", "anam",
  "nimra", "sumera", "sumaira", "kausar", "kousar", "bano", "begum", "bibi", "khatoon",
  "sultana", "parveen", "perveen", "nasreen", "yasmeen", "yasmin", "shabana", "shaista",
  "ruksana", "rukhsana", "rubina", "samina", "tahira", "zahida", "sajida", "humaira", "maria",
  "mehwish", "misbah", "mahnoor", "laiba", "alishba", "areeba", "kinza", "komal", "neha",
  "nida", "saba", "sadaf", "saher", "saima", "salma", "samiya", "sania", "sara", "sarah",
  "seema", "shagufta", "shahnaz", "shama", "shumaila", "sonia", "sumbal", "tayyaba", "tooba",
  "warda", "yusra", "zoya", "zulekha", "afshan", "amber", "anila", "asma", "attia", "azra",
  "farzana", "fauzia", "fouzia", "ghazala", "hafsa", "javeria", "kanwal", "lubna", "madeeha",
]);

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
  [/\bI\s+BAN\b/gi, "IBAN"],
  [/\s{2,}/g, " "],
];

function applySpacingCleanup(raw: string): string {
  let out = raw;
  for (const [re, replacement] of COMMON_SPACING_FIXES) {
    out = out.replace(re, replacement);
  }
  return out.replace(/\s+,/g, ",").trim();
}

function parseFlexibleDate(raw: string): Date | null {
  const s = raw.trim();
  if (!s) return null;
  let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (m) {
    const dt = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    if (dt.getFullYear() === Number(m[1]) && dt.getMonth() === Number(m[2]) - 1) return dt;
  }
  m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
  if (m) {
    const dt = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
    if (dt.getFullYear() === Number(m[3]) && dt.getMonth() === Number(m[2]) - 1) return dt;
  }
  return null;
}

function detectValueShape(samples: string[]): { fieldKey: string; confidence: number } | null {
  const clean = samples.map((s) => s.trim()).filter(Boolean);
  if (clean.length === 0) return null;

  const hits = (re: RegExp) => clean.filter((s) => re.test(s)).length;

  if (hits(/^PK\d{2}[A-Z]{4}\d{16}$/i) > 0) return { fieldKey: "iban", confidence: 98 };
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
  if (fieldKey === "iban") return /^PK\d{2}[A-Z]{4}\d{16}$/i.test(v.replace(/\s+/g, ""));
  if (fieldKey === "identity_no" || fieldKey === "next_of_kin_cnic") {
    return v.replace(/\D/g, "").length === 13;
  }
  if (fieldKey === "mobile_no" || fieldKey === "next_of_kin_contact") {
    const d = v.replace(/\D/g, "");
    return d.length >= 10 && d.length <= 13 && !/^\d{5}-\d{7}-\d$/.test(v);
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
  if (fieldKey === "iban") return !/^[A-Z]{2}\d{2}[A-Z0-9]{10,30}$/i.test(v.replace(/\s+/g, ""));
  if (fieldKey === "identity_no" || fieldKey === "next_of_kin_cnic") {
    return v.replace(/\D/g, "").length !== 13;
  }
  if (fieldKey === "mobile_no" || fieldKey === "next_of_kin_contact") {
    const d = v.replace(/\D/g, "");
    return d.length < 10 || d.length > 13 || /^\d{5}-\d{7}-\d$/.test(v);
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

    // Strict fallback shape scan only for globally unambiguous formats (IBAN & Email)
    if (!existing?.value.trim() && !hasExplicitBlankCell) {
      let shapeMatch: { text: string; page: number; lineText: string } | null = null;
      if (rule.key === "iban") {
        for (const line of doc.lines) {
          const m = line.text.replace(/\s+/g, "").match(/PK\d{2}[A-Z]{4}\d{16}/i);
          if (m) {
            shapeMatch = { text: m[0].toUpperCase(), page: line.page, lineText: line.text };
            break;
          }
        }
      } else if (rule.key === "email_address") {
        for (const line of doc.lines) {
          const m = line.text.match(/\b[^\s@]+@[^\s@]+\.[^\s@]{2,}\b/);
          if (m) {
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
  ]);

  const ruleByKey = new Map(template.fields.map((r) => [r.key, r]));

  for (const field of currentFields) {
    // Only rescue truly missing fields that were NOT grounded as blank cells on the PDF
    if (field.value.trim() || field.sourceLabel) continue;
    // Strict blank preservation: never guess Next of Kin, Employer Name, or Designation when absent
    if (NEVER_RESCUE_KEYS.has(field.key)) continue;
    const rule = ruleByKey.get(field.key);
    if (!rule) continue;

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
      // Never pull repeated applicant fields from Specimen Signature Card page
      if (/SIGNATURE\s+CARD/i.test(pair.section || "")) continue;
      // Never rescue CNIC Issue / Expiry dates from a generic bare "Date" label
      if (
        (rule.key === "cnic_issue_date" || rule.key === "cnic_expiry_date") &&
        !/issue|issued|expir|valid|اجراء|تنسیخ|میعاد/i.test(pair.label)
      ) {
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
      else if (rule.key === "iban" && entity === "iban") entityBonus = 25;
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
        const matchesBank = rule.key === "branch" && entity === "bank";
        if (matchesCity || matchesOcc || matchesBank) {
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
  values: Record<string, string>
): AiAuditResult {
  const findings: AiAuditFinding[] = [];
  const val = (k: string) => (values[k] ?? "").trim();

  const title = val("title_of_account") || val("name_as_per_cnic");
  const gender = val("gender").toUpperCase();
  const cnic = val("identity_no");
  const cnicDigits = cnic.replace(/\D/g, "");
  const ibanRaw = val("iban");
  const ibanClean = ibanRaw.replace(/\s+/g, "").toUpperCase();
  const accNo = val("account_number").replace(/\D/g, "");
  const mobile = val("mobile_no");
  const debitName = val("name_on_debit_card");
  const religion = val("religion").toLowerCase();
  const zakatExempt = val("zakat_exempted").toLowerCase();
  const pep = val("pep_exposed").toLowerCase();
  const dob = parseFlexibleDate(val("date_of_birth"));
  const issueDt = parseFlexibleDate(val("cnic_issue_date"));
  const expiryDt = parseFlexibleDate(val("cnic_expiry_date"));

  // A. NADRA CNIC last-digit parity vs Gender (Pakistan banking rule: odd = Male, even = Female)
  if (cnicDigits.length === 13 && (gender === "MALE" || gender === "FEMALE")) {
    const lastDigit = Number(cnicDigits[12]);
    const cnicImplies = lastDigit % 2 === 1 ? "MALE" : "FEMALE";
    if (cnicImplies !== gender) {
      findings.push({
        fieldKey: "gender",
        severity: "error",
        title: "Gender contradicts CNIC digit",
        detail: `CNIC ends in "${lastDigit}" (${lastDigit % 2 === 1 ? "odd = MALE" : "even = FEMALE"} under NADRA numbering), but Gender is "${gender}". Confirm against original CNIC copy.`,
        suggestedValue: cnicImplies,
      });
    }
  }

  // B. Common Name vs Gender semantic hint (only if CNIC parity didn't already flag it)
  if (
    title &&
    (gender === "MALE" || gender === "FEMALE") &&
    !findings.some((f) => f.fieldKey === "gender")
  ) {
    const tokens = title.toLowerCase().split(/\s+/).filter(Boolean);
    const maleHits = tokens.filter((t) => MALE_NAMES.has(t)).length;
    const femaleHits = tokens.filter((t) => FEMALE_NAMES.has(t)).length;
    if (gender === "FEMALE" && maleHits >= 1 && femaleHits === 0) {
      findings.push({
        fieldKey: "gender",
        severity: "warning",
        title: "Name & Gender look mismatched",
        detail: `"${title}" normally indicates a male applicant, but Gender is marked "FEMALE". Verify against CNIC.`,
        suggestedValue: "MALE",
      });
    } else if (gender === "MALE" && femaleHits >= 1 && maleHits === 0) {
      findings.push({
        fieldKey: "gender",
        severity: "warning",
        title: "Name & Gender look mismatched",
        detail: `"${title}" normally indicates a female applicant, but Gender is marked "MALE". Verify against CNIC.`,
        suggestedValue: "FEMALE",
      });
    }
  }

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

  // F. IBAN format, MOD-97 checksum & bank identification
  if (ibanRaw) {
    if (ibanRaw !== ibanClean && isValidIbanMod97(ibanClean)) {
      findings.push({
        fieldKey: "iban",
        severity: "warning",
        title: "IBAN has extra spaces or lowercase",
        detail: "Remove spaces and use uppercase for core banking upload.",
        suggestedValue: ibanClean,
      });
    } else if (!isValidIbanMod97(ibanClean)) {
      findings.push({
        fieldKey: "iban",
        severity: "error",
        title: "Invalid IBAN checksum",
        detail: `"${ibanRaw}" failed ISO 13616 MOD-97 verification. Recheck digits on form.`,
        suggestedValue: "",
      });
    } else if (ibanClean.startsWith("PK")) {
      const bankCode = ibanClean.slice(4, 8);
      const bankName = PK_BANK_CODES[bankCode];
      if (accNo.length >= 6 && !ibanClean.endsWith(accNo)) {
        findings.push({
          fieldKey: "account_number",
          severity: "error",
          title: "Account # disagrees with IBAN",
          detail: `Account "${accNo}" does not match the end of IBAN "${ibanClean}".`,
          suggestedValue: "",
        });
      } else if (bankName) {
        findings.push({
          fieldKey: "iban",
          severity: "info",
          title: `Verified ${bankCode} IBAN`,
          detail: `Checksum passed for ${bankName}.`,
          suggestedValue: "",
        });
      }
    }
  }

  // G. Debit card name vs Account Title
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

  if (dob) {
    const today = new Date();
    const age =
      today.getFullYear() -
      dob.getFullYear() -
      (today < new Date(today.getFullYear(), dob.getMonth(), dob.getDate()) ? 1 : 0);
    if (age < 18 && age >= 0) {
      findings.push({
        fieldKey: "date_of_birth",
        severity: "warning",
        title: "Minor applicant detected",
        detail: `Applicant is ${age} years old — confirm guardian/minor documentation.`,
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

  // Keep top 8 highest-priority findings (errors -> warnings -> info)
  const rank = { error: 0, warning: 1, info: 2 };
  const sorted = findings.sort((a, b) => rank[a.severity] - rank[b.severity]).slice(0, 8);

  const errCount = sorted.filter((f) => f.severity === "error").length;
  const warnCount = sorted.filter((f) => f.severity === "warning").length;

  let verdict = "Looks clean — no discrepancies found by offline AI checks.";
  if (errCount > 0) {
    verdict = `Found ${errCount} critical ${errCount === 1 ? "issue" : "issues"}${
      warnCount > 0 ? ` and ${warnCount} review item${warnCount === 1 ? "" : "s"}` : ""
    } to check before approval.`;
  } else if (warnCount > 0) {
    verdict = `Found ${warnCount} item${warnCount === 1 ? "" : "s"} worth a quick human review before approval.`;
  }

  return { verdict, findings: sorted };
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

    for (const field of template.fields) {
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
    if (shapeHit && validFieldKeys.has(shapeHit.fieldKey)) {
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
