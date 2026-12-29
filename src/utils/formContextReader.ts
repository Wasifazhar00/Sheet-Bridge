import * as XLSX from "xlsx";
import type {
  FormEntityRole,
  FormPurpose,
  FormSentenceContext,
  FormSheetContextProfile,
} from "../types";
import { parseFlexibleDate } from "./validation";

const MAX_SCAN_ROWS = 260;
const MAX_SCAN_COLS = 36;

export interface ApplicantStatusProfile {
  /** True when DOB indicates age < 18 */
  isMinor: boolean;
  /** True when DOB indicates age >= 18 */
  isMajor: boolean;
  /** Computed age in whole years when DOB is parseable */
  ageYears: number | null;
  /** True when occupation/source indicates unemployed, student, or housewife/homemaker */
  isDependent: boolean;
  isUnemployed: boolean;
  isStudent: boolean;
  isHousewife: boolean;
  /** True when applicant has independent salaried or business income */
  isIndependentEarner: boolean;
  /** Human-readable status summary (e.g. "Minor (15 yrs) · Student") */
  labels: string[];
  /** True when Funds Provider details are expected by banking policy */
  needsFundsProvider: boolean;
}

function cleanText(raw: string): string {
  return raw
    .replace(/[\r\n\t\u00A0]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function isPlaceholderOrRule(text: string): boolean {
  if (!text) return true;
  if (/^[\d.,/\-+:=_\s]+$/.test(text)) return true;
  return false;
}

function getMergeOriginMap(ws: XLSX.WorkSheet): Map<string, { r: number; c: number }> {
  const map = new Map<string, { r: number; c: number }>();
  const merges = ws["!merges"] ?? [];
  for (const mg of merges) {
    for (let r = mg.s.r; r <= mg.e.r; r++) {
      for (let c = mg.s.c; c <= mg.e.c; c++) {
        if (r === mg.s.r && c === mg.s.c) continue;
        map.set(`${r},${c}`, { r: mg.s.r, c: mg.s.c });
      }
    }
  }
  return map;
}

function readStaticCellText(
  ws: XLSX.WorkSheet,
  row: number,
  col: number,
  mergeMap: Map<string, { r: number; c: number }>
): string {
  const key = `${row},${col}`;
  // Skip non-origin cells of merged ranges so we don't duplicate the same sentence across columns
  if (mergeMap.has(key)) return "";
  const cell = ws[XLSX.utils.encode_cell({ r: row, c: col })] as XLSX.CellObject | undefined;
  if (!cell || cell.f) return "";
  const raw = cell.w !== undefined ? String(cell.w) : cell.v !== undefined ? String(cell.v) : "";
  return cleanText(raw);
}

function readLineForRow(
  ws: XLSX.WorkSheet,
  row: number,
  maxCol: number,
  mergeMap: Map<string, { r: number; c: number }>,
  markCol?: number
): { sentence: string; precedingWords: string; hasText: boolean } {
  const parts: string[] = [];
  const beforeParts: string[] = [];
  for (let c = 0; c <= maxCol; c++) {
    if (markCol !== undefined && c === markCol) {
      parts.push("[VALUE]");
      continue;
    }
    const text = readStaticCellText(ws, row, c, mergeMap);
    if (!text || isPlaceholderOrRule(text)) continue;
    parts.push(text);
    if (markCol !== undefined && c < markCol) {
      beforeParts.push(text);
    }
  }
  const sentence = cleanText(parts.join(" ")).slice(0, 220);
  const beforeAll = cleanText(beforeParts.join(" "));
  // Keep the last ~10 words immediately preceding [VALUE]
  const beforeTokens = beforeAll ? beforeAll.split(" ") : [];
  const precedingWords = beforeTokens.slice(-10).join(" ");
  const hasText = parts.some((p) => p !== "[VALUE]" && p.length >= 2);
  return { sentence, precedingWords, hasText };
}

function isHeadingLikeLine(text: string): boolean {
  const t = text.trim();
  if (t.length < 4 || t.length > 96) return false;
  if (
    /^(section|part)\s*[a-z0-9]/i.test(t) ||
    /(details?|particulars?|declaration|undertaking|information|application|profile|applicant|minor|joint|funds?\s*provider|beneficiary|remitter|next\s*of\s*kin|nominee|guardian|account\s*holder|income|employment|business)\s*:?\s*$/i.test(
      t
    )
  ) {
    return true;
  }
  const letters = t.replace(/[^A-Za-z]/g, "");
  if (letters.length >= 5 && letters === letters.toUpperCase() && !/\d{5}-\d{7}-\d/.test(t)) {
    return true;
  }
  return false;
}

/**
 * Classifies a form sheet's prose text + tab name to determine its real banking purpose,
 * target entity roles (minor/major/unemployed/student/housewife/funds provider/remitter/joint),
 * and which account packet types it belongs to. 100% offline.
 */
export function analyzeFormSheetContext(
  sheetName: string,
  ws: XLSX.WorkSheet
): FormSheetContextProfile {
  const ref = ws["!ref"];
  if (!ref) {
    return {
      formPurpose: "general",
      targetRoles: ["customer"],
      accountHints: [],
      summary: "Empty or unformatted sheet.",
      keyLines: [],
      sentenceLinkCount: 0,
    };
  }

  const range = XLSX.utils.decode_range(ref);
  const maxRow = Math.min(range.e.r, MAX_SCAN_ROWS);
  const maxCol = Math.min(range.e.c, MAX_SCAN_COLS);
  const mergeMap = getMergeOriginMap(ws);

  const lines: string[] = [];
  for (let r = range.s.r; r <= maxRow; r++) {
    const { sentence, hasText } = readLineForRow(ws, r, maxCol, mergeMap);
    if (hasText && sentence.length >= 4) {
      lines.push(sentence);
    }
  }

  const combined = `${sheetName}\n${lines.join("\n")}`.toLowerCase();
  const titleText = `${sheetName} ${lines.slice(0, 6).join(" ")}`.toLowerCase();

  // Detect purpose using prose lines FIRST (works even if tab is named "Sheet3" or "Form B")
  let formPurpose: FormPurpose = "general";
  if (/(funds?\s*provider|provider\s+of\s+funds?|funds?\s+are\s+(being\s+)?provided\s+by|providing\s+funds?\s+(to|for)|source\s+of\s+funds?\s+provider|family\s+funds?)/.test(titleText) ||
      /(funds?\s+are\s+(being\s+)?provided\s+by|in\s+(my|the)\s+capacity\s+(of|as)\s+(father|mother|husband|guardian|brother|parent|spouse))/.test(combined)) {
    formPurpose = "funds-provider";
  } else if (/(unemploy|student|house\s*wife|housewife|homemaker|dependent\s+declaration|no\s+independent\s+source|not\s+employed|not\s+working)/.test(combined) &&
             /(decl|declaration|undertak|confirm|certify|hereby|source\s+of\s+funds?|funds?\s+provided)/.test(combined)) {
    formPurpose = "dependent-declaration";
  } else if (/(either\s+or\s+survivor|joint\s+(account|holder|applicant)|minor\s+(account|applicant|child|son|daughter)|natural\s+guardian|second\s+applicant)/.test(combined)) {
    formPurpose = "joint-minor";
  } else if (/(home\s*remit|e[\s-]*remit|remittance|remitter\s+details|beneficiary\s+details|sending\s+country|foreign\s+remittance)/.test(combined)) {
    formPurpose = "remittance";
  } else if (/(business\s+visit|site\s+visit|visit\s+report|verification\s+of\s+business|physical\s+verification)/.test(combined)) {
    formPurpose = "business-visit";
  } else if (/\b(asaan|assan|asan)\b/.test(combined)) {
    formPurpose = "asaan";
  } else if (/\b(fatca|crs|w-9|w-8ben|tax\s+residency|us\s+person)\b/.test(titleText)) {
    formPurpose = "fatca-crs";
  } else if (/\b(pep|politically\s+exposed)\b/.test(titleText)) {
    formPurpose = "pep";
  } else if (/\b(kfs|key\s+fact\s+statement)\b/.test(titleText)) {
    formPurpose = "kfs";
  } else if (/(terms\s+and\s+conditions|terms\s*&\s*conditions)/.test(titleText)) {
    formPurpose = "terms";
  } else if (/(specimen\s+signature|signature\s+differ|signature\s+card|mismatch\s+in\s+signature)/.test(combined)) {
    formPurpose = "signature";
  } else if (/(kyc|cdd|customer\s+due\s+diligence|know\s+your\s+customer)/.test(titleText)) {
    formPurpose = "kyc-cdd";
  } else if (/(request\s+for\s+opening|account\s+opening\s+(form|letter|application)|opening\s+of\s+account)/.test(combined)) {
    formPurpose = "account-opening";
  }

  const roles = new Set<FormEntityRole>();
  if (/(customer\s+name|applicant\s+name|my\s+name\s+is|account\s+holder|title\s+of\s+account|principal\s+applicant)/.test(combined)) {
    roles.add("customer");
  }
  if (/\b(minor|under\s+18|below\s+18|natural\s+guardian|minor\s+son|minor\s+daughter)\b/.test(combined)) {
    roles.add("minor");
    roles.add("dependent");
  }
  if (/\b(major|above\s+18|adult\s+applicant|attaining\s+majority)\b/.test(combined)) {
    roles.add("major");
  }
  if (/\bunemploy(ed)?\b|no\s+independent\s+(source|income)|not\s+employed/.test(combined)) {
    roles.add("unemployed");
    roles.add("dependent");
  }
  if (/\bstudent\b|studying\s+in|educational\s+expense/.test(combined)) {
    roles.add("student");
    roles.add("dependent");
  }
  if (/\b(house\s*wife|housewife|homemaker|household\s+lady)\b/.test(combined)) {
    roles.add("housewife");
    roles.add("dependent");
  }
  if (/(funds?\s*provider|provided\s+by|providing\s+funds?|in\s+capacity\s+of|funds?\s+from|source\s+of\s+funds?\s+provider|financier|guardian)/.test(combined)) {
    roles.add("funds-provider");
  }
  if (/(joint\s+holder|joint\s+applicant|co-?applicant|either\s+or\s+survivor|applicant\s*2|holder\s*2)/.test(combined)) {
    roles.add("joint-holder");
  }
  if (/(remitter|sender\s+name|sending\s+country|home\s*remit|e[\s-]*remit)/.test(combined)) {
    roles.add("remitter");
  }
  if (/(next\s+of\s+kin|nominee|beneficiary\s+after\s+death)/.test(combined)) {
    roles.add("nok");
  }
  if (roles.size === 0) roles.add("customer");

  const accountHints: FormSheetContextProfile["accountHints"] = [];
  if (formPurpose === "asaan" || /\b(asaan|assan|asan)\b/.test(combined)) {
    accountHints.push("asaan");
  }
  if (formPurpose === "remittance" || roles.has("remitter")) {
    accountHints.push("remittance");
  }
  if (
    formPurpose === "funds-provider" ||
    formPurpose === "dependent-declaration" ||
    formPurpose === "joint-minor" ||
    roles.has("minor") ||
    roles.has("dependent")
  ) {
    accountHints.push("joint-minor-eos");
  }
  if (formPurpose === "business-visit" || /(sole\s+proprietor|business\s+premises|nature\s+of\s+business)/.test(combined)) {
    accountHints.push("business");
  }
  if (/(salaried|govt\.?\s*employee|government\s*employee|service\s+card|salary\s+slip|pensioner)/.test(combined)) {
    accountHints.push("salaried");
  }

  // Pick up to 6 informative lines (titles + declaration lines mentioning roles)
  const interestingLines = lines.filter((ln) =>
    /(funds?\s*provider|provided\s+by|minor|major|unemploy|student|house\s*wife|housewife|joint|either\s+or\s+survivor|remitter|next\s+of\s+kin|nominee|customer\s+name|my\s+name\s+is|opening\s+of\s+account|capacity|guardian|declaration|business\s+visit|asaan|assan)/i.test(
      ln
    )
  );
  const keyLines = (interestingLines.length > 0 ? interestingLines : lines).slice(0, 6);

  const PURPOSE_SUMMARY: Record<FormPurpose, string> = {
    "funds-provider": "Funds Provider application / declaration (who supplies funds for minor, student, housewife, or unemployed applicant)",
    "dependent-declaration": "Dependent / Unemployed / Student / Housewife declaration (linked to a major Funds Provider)",
    "joint-minor": "Joint / Minor / Either-or-Survivor account form (separates minor/dependent vs guardian/major holder)",
    "remittance": "Home Remittance / e-Remittance form (uses Remitter / sender details separately from customer)",
    "business-visit": "Business / Site Visit verification report (for Business / Self-Employed accounts)",
    "asaan": "Asaan Account form (simplified single-holder personal account)",
    "salaried": "Salaried / Govt Employee account form",
    "kyc-cdd": "KYC / Customer Due Diligence profile",
    "fatca-crs": "FATCA / CRS tax residency self-certification",
    "pep": "PEP (Politically Exposed Person) declaration",
    "kfs": "Key Fact Statement (product charges & features)",
    "terms": "Terms & Conditions acknowledgement",
    "signature": "Specimen / Signature mismatch declaration",
    "account-opening": "Account Opening request / application for the primary customer",
    "general": "General linked bank form sheet",
  };

  return {
    formPurpose,
    targetRoles: Array.from(roles),
    accountHints: Array.from(new Set(accountHints)),
    summary: PURPOSE_SUMMARY[formPurpose],
    keyLines,
    sentenceLinkCount: 0,
  };
}

/**
 * Finds the nearest meaningful section heading strictly above `targetRow` on a form sheet.
 */
function findActiveSectionHeading(
  ws: XLSX.WorkSheet,
  targetRow: number,
  maxCol: number,
  mergeMap: Map<string, { r: number; c: number }>
): string {
  for (let r = targetRow - 1; r >= Math.max(0, targetRow - 16); r--) {
    const { sentence, hasText } = readLineForRow(ws, r, maxCol, mergeMap);
    if (hasText && isHeadingLikeLine(sentence)) {
      return sentence.slice(0, 90);
    }
  }
  return "";
}

function inferSlotFromSentence(preceding: string, sentence: string): string | undefined {
  const p = preceding.toLowerCase();
  const s = sentence.toLowerCase();
  const probe = p.length >= 2 ? p : s;

  if (/\b(in\s+capacity\s+of|capacity\s+as|capacity)\b/.test(probe)) return "capacity";
  if (/\b(funds?\s+from|source\s+of\s+funds?|provided\s+through)\b/.test(probe)) return "funds_from";
  if (/\b(cnic|snic|nic|id\s*(?:no|number|card))\b/.test(probe)) return "cnic";
  if (/\b(father|husband|s\/o|w\/o|d\/o|walid|shohar)\b/.test(probe) && !/\bname\s+of\s+funds?\s*provider\b/.test(probe)) {
    return "father_name";
  }
  if (/\b(mother|m\/o)\b/.test(probe)) return "mother_name";
  if (/\b(mobile|cell|phone|contact|tel|whatsapp)\b/.test(probe)) return "mobile";
  if (/\b(address|adress|addr|residing\s+at|resident\s+of|located\s+at)\b/.test(probe)) return "address";
  if (/\b(relationship|relation|rishta)\b/.test(probe)) return "relationship";
  if (/\b(country|residing\s+in|sending\s+country)\b/.test(probe)) return "country";
  if (/\b(date\s+of\s+birth|dob|born\s+on)\b/.test(probe)) return "dob";
  if (/\b(occupation|profession|services?\s+as|working\s+as|nature\s+of\s+business)\b/.test(probe)) return "occupation";
  if (/\b(my\s+name\s+is|customer\s+name|applicant\s+name|full\s+name|name\s+of|name\s+as\s+per|name)\b/.test(probe)) return "name";
  if (/\b(title\s+of\s+account|account\s+title)\b/.test(probe)) return "title";
  return undefined;
}

/**
 * Infers the exact entity role expected at a specific formula cell on a form sheet
 * by reading: (1) immediate words before `[VALUE]`, (2) full line sentence, (3) active
 * sub-heading above the row, and (4) the sheet's overall read purpose.
 */
function inferEntityRoleFromContext(
  precedingWords: string,
  sentence: string,
  sectionHeading: string,
  sheetContext: FormSheetContextProfile
): { role: FormEntityRole; dependentCue: boolean } {
  const pre = precedingWords.toLowerCase();
  const sen = sentence.toLowerCase();
  const head = sectionHeading.toLowerCase();

  const dependentCue =
    /\b(minor|student|house\s*wife|housewife|homemaker|unemploy(ed)?|dependent|no\s+independent\s+income)\b/.test(
      `${sen} ${head}`
    );

  // Strongest signal: immediate words or full sentence directly around [VALUE]
  if (/\b(remitter|sender|sending\s+from|remittance\s+from|foreign\s+sender)\b/.test(pre) ||
      /\b(remitter\s*(name|cnic|address|adress|phone|mobile|country|relation))\b/.test(sen)) {
    return { role: "remitter", dependentCue };
  }
  if (
    /\b(funds?\s*provider|provided\s+by|providing\s+funds?|financier|in\s+capacity\s+of|funds?\s+from|guardian)\b/.test(pre) ||
    /\b(funds?\s*provider\s*(name|cnic|father|husband|address|adress|phone|mobile|capacity)|funds?\s+are\s+(being\s+)?provided\s+by)\b/.test(sen) ||
    /\b(who\s+supports?\s+me|supports?\s+me\s+financially|financially\s+supports?\s+me|funds?\s+to\s+be\s+received|funds?\s+(?:will\s+)?come\s+from|will\s+come\s+from\s+my|received\s+in\s+this\s+account\s+will\s+come\s+from|source\s+of\s+funds?\s+of|beneficial\s+owner|his\s+name\s+is|her\s+name\s+is|his\/?\s*her\s+name\s+is|his\/?\s*her\s+father|he\s+is\s+my|she\s+is\s+my|whose\s+name\s+is)\b/.test(sen) ||
    (/\b(funds?|financ\w*|support\w*)\b/.test(sen) && /\b(from\s+my|come\s+from|provided\s+by|sender|third\s*party|relative|parent|father|husband|mother|brother|guardian)\b/.test(sen))
  ) {
    return { role: "funds-provider", dependentCue };
  }
  if (/\b(next\s+of\s+kin|nominee|beneficiary\s+in\s+case\s+of\s+death|nomination)\b/.test(`${pre} ${sen}`)) {
    return { role: "nok", dependentCue };
  }
  if (/\b(joint\s*(holder|applicant)\s*2|second\s*(holder|applicant)|co-?applicant|applicant\s*2)\b/.test(`${pre} ${sen}`)) {
    return { role: "joint-holder", dependentCue };
  }
  if (/\b(minor\s*(name|cnic|b-?form|child|son|daughter)|name\s+of\s+minor)\b/.test(`${pre} ${sen}`)) {
    return { role: "minor", dependentCue: true };
  }
  if (/\b(my\s+name\s+is|customer\s+name|account\s+holder\s+name|applicant\s+name|i\s+am\s+providing\s+my\s+services|applicant'?s?\s+own|for\s+my\s+family|supporting\s+my\s+family)\b/.test(`${pre} ${sen}`)) {
    return { role: "customer", dependentCue };
  }

  // Next signal: active sub-heading above this row (e.g. "SECTION B: FUNDS PROVIDER DETAILS")
  if (head) {
    if (/(funds?\s*provider|provider\s+details|guardian\s+details|financier)/.test(head)) {
      return { role: "funds-provider", dependentCue };
    }
    if (/(remitter|sender|remittance\s+details)/.test(head)) {
      return { role: "remitter", dependentCue };
    }
    if (/(next\s+of\s+kin|nominee|nok)/.test(head)) {
      return { role: "nok", dependentCue };
    }
    if (/(minor\s+details|dependent\s+details|student\s+details)/.test(head)) {
      return { role: "minor", dependentCue: true };
    }
    if (/(joint\s+holder|second\s+applicant|applicant\s*2)/.test(head)) {
      return { role: "joint-holder", dependentCue };
    }
    if (/(customer\s+details|applicant\s+details|personal\s+info|account\s+holder)/.test(head)) {
      return { role: "customer", dependentCue };
    }
  }

  // Fallback: overall read form-sheet purpose
  if (sheetContext.formPurpose === "funds-provider") {
    return { role: "funds-provider", dependentCue };
  }
  if (sheetContext.formPurpose === "remittance") {
    return { role: "remitter", dependentCue };
  }
  if (sheetContext.formPurpose === "dependent-declaration" && dependentCue) {
    return { role: "dependent", dependentCue: true };
  }
  return { role: "customer", dependentCue };
}

/**
 * Extracts a full sentence-level context snapshot for a specific formula cell on a Form sheet.
 * Reads the entire row word-to-word, tracks the active section heading above it,
 * and infers which entity role + field slot belong at that position.
 */
export function extractCellSentenceContext(
  sheetName: string,
  ws: XLSX.WorkSheet,
  row: number,
  col: number,
  sheetContext: FormSheetContextProfile
): FormSentenceContext | null {
  const ref = ws["!ref"];
  if (!ref) return null;
  const range = XLSX.utils.decode_range(ref);
  const maxCol = Math.min(range.e.c, MAX_SCAN_COLS);
  const mergeMap = getMergeOriginMap(ws);

  const { sentence, precedingWords, hasText } = readLineForRow(ws, row, maxCol, mergeMap, col);
  let effSentence = sentence;
  let effPreceding = precedingWords;

  // If the value cell sits alone on a row (table/form label above it), look 1 row above for context
  if (!hasText && row > 0) {
    const above = readLineForRow(ws, row - 1, maxCol, mergeMap);
    if (above.hasText) {
      effSentence = `${above.sentence} -> [VALUE]`.slice(0, 220);
      effPreceding = above.sentence.split(" ").slice(-10).join(" ");
    }
  }

  if (!effSentence || effSentence === "[VALUE]") return null;

  const sectionHeading = findActiveSectionHeading(ws, row, maxCol, mergeMap);
  const { role, dependentCue } = inferEntityRoleFromContext(
    effPreceding,
    effSentence,
    sectionHeading,
    sheetContext
  );
  const expectedSlot = inferSlotFromSentence(effPreceding, effSentence);

  return {
    sheetName,
    sentence: effSentence,
    precedingWords: effPreceding,
    sectionHeading: sectionHeading || undefined,
    expectedRole: role,
    expectedSlot,
    dependentCue: dependentCue || undefined,
  };
}

/**
 * Determines applicant age (Minor vs Major) and employment/dependency status
 * (Unemployed, Student, Housewife, Salaried, Business) from extracted PDF values.
 * Used by Offline AI to verify who is the dependent vs who is the Funds Provider.
 */
export function classifyApplicantStatus(values: Record<string, string>): ApplicantStatusProfile {
  const dobRaw = (values.date_of_birth || "").trim();
  const dob = dobRaw ? parseFlexibleDate(dobRaw) : null;
  let ageYears: number | null = null;
  let isMinor = false;
  let isMajor = false;
  if (dob) {
    const today = new Date();
    const age =
      today.getFullYear() -
      dob.getFullYear() -
      (today < new Date(today.getFullYear(), dob.getMonth(), dob.getDate()) ? 1 : 0);
    if (age >= 0 && age <= 120) {
      ageYears = age;
      isMinor = age < 18;
      isMajor = age >= 18;
    }
  }

  const hay = [
    values.occupation || "",
    values.profession || "",
    values.source_of_income || "",
    values.source_of_funds || "",
    values.employment_status || "",
    values.customer_type || "",
    values.account_type || "",
  ]
    .join(" ")
    .toLowerCase();

  const isHousewife = /\b(house\s*wife|housewife|homemaker|household)\b/.test(hay);
  const isStudent = /\bstudent\b/.test(hay);
  const isUnemployed = /\b(unemploy(ed)?|jobless|no\s+income|dependent|nil\s+income|non[\s-]*earning)\b/.test(hay);
  const isDependent = isMinor || isHousewife || isStudent || isUnemployed;
  const isIndependentEarner =
    !isDependent &&
    /\b(salaried|salary|govt|government|business|self[\s-]*employ|sole\s*prop|trader|shop|merchant|pension|landlord|agriculture|farmer|freelanc|employee|officer|teacher|engineer|doctor)\b/.test(
      hay
    );

  const labels: string[] = [];
  if (isMinor && ageYears !== null) labels.push(`Minor (${ageYears} yrs)`);
  else if (isMajor && ageYears !== null) labels.push(`Major (${ageYears} yrs)`);
  if (isHousewife) labels.push("Housewife");
  if (isStudent) labels.push("Student");
  if (isUnemployed) labels.push("Unemployed");
  if (isIndependentEarner) labels.push("Earning / Independent");

  return {
    isMinor,
    isMajor,
    ageYears,
    isDependent,
    isUnemployed,
    isStudent,
    isHousewife,
    isIndependentEarner,
    labels,
    needsFundsProvider: isDependent,
  };
}
