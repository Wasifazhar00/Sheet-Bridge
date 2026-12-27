import type { ExtractedFieldValue, FieldType, FieldValidationIssue, SheetTemplate } from "../types";

import { convertUrduDigitsToAscii } from "./urduText";

export interface ValidationContext {
  /** True when evaluating a minor/dependent record where applicant should be under 18. */
  isMinorMode?: boolean;
  /** Optional shared/expected account title (e.g. joint account title) for cross-check. */
  referenceTitle?: string;
  /** Optional applicant role label. */
  applicantRole?: string;
  /** Optional override for current date (for deterministic testing). */
  today?: Date;
}

const MONTH_NAME_MAP: Record<string, number> = {
  // English short & full
  jan: 1, january: 1,
  feb: 2, february: 2,
  mar: 3, march: 3,
  apr: 4, april: 4,
  may: 5,
  jun: 6, june: 6,
  jul: 7, july: 7,
  aug: 8, august: 8,
  sep: 9, sept: 9, september: 9,
  oct: 10, october: 10,
  nov: 11, november: 11,
  dec: 12, december: 12,
  // Urdu month names
  "جنوری": 1,
  "فروری": 2,
  "مارچ": 3,
  "اپریل": 4,
  "مئی": 5,
  "جون": 6,
  "جولائی": 7,
  "اگست": 8,
  "ستمبر": 9,
  "اکتوبر": 10,
  "نومبر": 11,
  "دسمبر": 12,
};

function expandTwoDigitYear(yy: number): number {
  return yy < 50 ? 2000 + yy : 1900 + yy;
}

function buildVerifiedDate(year: number, month: number, day: number): Date | null {
  if (!Number.isInteger(year) || !Number.isInteger(month) || !Number.isInteger(day)) return null;
  if (year < 1900 || year > 2150) return null;
  if (month < 1 || month > 12) return null;
  if (day < 1 || day > 31) return null;
  const dt = new Date(year, month - 1, day);
  if (dt.getFullYear() === year && dt.getMonth() === month - 1 && dt.getDate() === day) {
    return dt;
  }
  return null;
}

function parseMonthToken(token: string): number | null {
  const clean = token.replace(/[.,۔]/g, "").trim().toLowerCase();
  return MONTH_NAME_MAP[clean] ?? null;
}

function isLifetimeKeyword(raw: string): boolean {
  return /^(life\s*time|lifetime|n\/?a\s*-?\s*lifetime)$/i.test(raw.trim());
}

/**
 * Parses virtually all real-world banking, Excel, international, Pakistani, and Urdu date formats:
 * - YYYY-MM-DD, YYYY/MM/DD, YYYY.MM.DD, YYYY MM DD, YYYYMMDD
 * - DD-MM-YYYY, DD/MM/YYYY, DD.MM.YYYY, DD MM YYYY (also handles unambiguous MM/DD/YYYY when 2nd > 12)
 * - 2-digit years (DD-MM-YY, DD/MM/YY, DD.MM.YY, DD-MMM-YY) with pivot < 50 => 20xx
 * - Named months in English & Urdu: "23 Dec 2026", "23-December-2026", "Dec 23, 2026", "2026 Dec 23", "۲۳ دسمبر ۲۰۲۶"
 * - Excel serial date numbers (e.g. 46014 -> 2025-12-23, epoch 1899-12-30)
 * - Urdu/Arabic-Indic numerals (۰-۹, ٠-٩)
 * Rejects impossible calendar dates such as 31-02-2026 or 29-02-2025.
 */
export function parseFlexibleDate(raw: string): Date | null {
  if (!raw) return null;
  const s = convertUrduDigitsToAscii(String(raw))
    .replace(/[\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g, "")
    .replace(/[\u2013\u2014]/g, "-")
    .replace(/(\d{1,2})(?:st|nd|rd|th)\b/gi, "$1")
    .replace(/\s+/g, " ")
    .trim();
  if (!s) return null;

  // 1. Excel serial date number (e.g. 45000..80000; allow 1..80000 if strictly numeric without leading zero)
  if (/^\d{5}(?:\.\d+)?$/.test(s)) {
    const serial = Number(s);
    if (serial >= 1 && serial <= 80000) {
      const utcMs = Math.round((Math.floor(serial) - 25569) * 86400 * 1000);
      const u = new Date(utcMs);
      return buildVerifiedDate(u.getUTCFullYear(), u.getUTCMonth() + 1, u.getUTCDate());
    }
  }

  // 2. Compact YYYYMMDD or DDMMYYYY (8 digits without separators)
  let m = s.match(/^(\d{4})(\d{2})(\d{2})$/);
  if (m) {
    const ymd = buildVerifiedDate(Number(m[1]), Number(m[2]), Number(m[3]));
    if (ymd) return ymd;
  }
  m = s.match(/^(\d{2})(\d{2})(\d{4})$/);
  if (m) {
    const dmy = buildVerifiedDate(Number(m[3]), Number(m[2]), Number(m[1]));
    if (dmy) return dmy;
    const mdy = Number(m[1]) <= 12 && Number(m[2]) > 12 ? buildVerifiedDate(Number(m[3]), Number(m[1]), Number(m[2])) : null;
    if (mdy) return mdy;
  }

  // 3. ISO-like YYYY-MM-DD, YYYY/MM/DD, YYYY.MM.DD, YYYY MM DD
  m = s.match(/^(\d{4})[-/. ](\d{1,2})[-/. ](\d{1,2})(?:[T\s].*)?$/);
  if (m) {
    const y = Number(m[1]);
    const a = Number(m[2]);
    const b = Number(m[3]);
    return buildVerifiedDate(y, a, b) ?? (a > 12 && b <= 12 ? buildVerifiedDate(y, b, a) : null);
  }

  // 4. Numeric DD-MM-YYYY (or unambiguous MM/DD/YYYY when second slot > 12)
  m = s.match(/^(\d{1,2})[-/. ](\d{1,2})[-/. ](\d{4})(?:\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[ap]m)?)?$/i);
  if (m) {
    const first = Number(m[1]);
    const second = Number(m[2]);
    const y = Number(m[3]);
    if (first <= 12 && second > 12) {
      return buildVerifiedDate(y, first, second);
    }
    return buildVerifiedDate(y, second, first);
  }

  // 5. Numeric 2-digit year DD-MM-YY, DD/MM/YY, DD.MM.YY, DD MM YY
  m = s.match(/^(\d{1,2})[-/. ](\d{1,2})[-/. ](\d{2})$/);
  if (m) {
    const first = Number(m[1]);
    const second = Number(m[2]);
    const y = expandTwoDigitYear(Number(m[3]));
    if (first <= 12 && second > 12) {
      return buildVerifiedDate(y, first, second);
    }
    return buildVerifiedDate(y, second, first);
  }

  // 6. Day Month Year (English or Urdu): "23 Dec 2026", "23-December-2026", "23-Dec-26", "۲۳ دسمبر ۲۰۲۶"
  m = s.match(/^(\d{1,2})[-/.,\s]+([A-Za-z\u0600-\u06FF.]+)[-/,.\s]+(\d{2,4})$/);
  if (m) {
    const d = Number(m[1]);
    const mo = parseMonthToken(m[2]);
    if (mo) {
      const yrRaw = Number(m[3]);
      const y = m[3].length === 2 ? expandTwoDigitYear(yrRaw) : yrRaw;
      return buildVerifiedDate(y, mo, d);
    }
  }

  // 7. Month Day, Year: "Dec 23, 2026", "December 23 2026", "Dec 23 26"
  m = s.match(/^([A-Za-z\u0600-\u06FF.]+)[-/,.\s]+(\d{1,2})[-/,.\s]+(\d{2,4})$/);
  if (m) {
    const mo = parseMonthToken(m[1]);
    const d = Number(m[2]);
    if (mo) {
      const yrRaw = Number(m[3]);
      const y = m[3].length === 2 ? expandTwoDigitYear(yrRaw) : yrRaw;
      return buildVerifiedDate(y, mo, d);
    }
  }

  // 8. Year Month Day: "2026 Dec 23", "2026-Dec-23"
  m = s.match(/^(\d{4})[-/.,\s]+([A-Za-z\u0600-\u06FF.]+)[-/,.\s]+(\d{1,2})$/);
  if (m) {
    const y = Number(m[1]);
    const mo = parseMonthToken(m[2]);
    const d = Number(m[3]);
    if (mo) {
      return buildVerifiedDate(y, mo, d);
    }
  }

  return null;
}

export function isValidDateString(raw: string): boolean {
  return parseFlexibleDate(raw) !== null;
}

export function formatDateDMY(dt: Date): string {
  const dd = String(dt.getDate()).padStart(2, "0");
  const mm = String(dt.getMonth() + 1).padStart(2, "0");
  const yyyy = dt.getFullYear();
  return `${dd}-${mm}-${yyyy}`;
}

export function computeExactAgeYears(dob: Date, today: Date): number {
  let age = today.getFullYear() - dob.getFullYear();
  const monthDiff = today.getMonth() - dob.getMonth();
  if (monthDiff < 0 || (monthDiff === 0 && today.getDate() < dob.getDate())) {
    age -= 1;
  }
  return age;
}

function startOfDay(dt: Date): Date {
  return new Date(dt.getFullYear(), dt.getMonth(), dt.getDate());
}

function tokenizeName(raw: string): Set<string> {
  const stop = new Set(["MR", "MRS", "MS", "MISS", "DR", "MUHAMMAD", "MOHAMMAD", "MD", "BIN", "BINT", "S/O", "D/O", "W/O", "OF", "AND", "THE"]);
  const words = raw
    .toUpperCase()
    .replace(/[^A-Z0-9\s]/g, " ")
    .split(/\s+/)
    .map((w) => w.trim())
    .filter((w) => w.length >= 2 && !stop.has(w));
  return new Set(words);
}

function hasBusinessOrJointHint(title: string): boolean {
  return (
    /[&/\\+]/.test(title) ||
    /\b(AND|TRADERS|ENTERPRISES|ENTERPRISE|TRADING|CORP|CORPORATION|PVT|LTD|LIMITED|COMPANY|CO|STORES|STORE|BROTHERS|SONS|ASSOCIATES|SERVICES|INDUSTRIES|AGENCY|PHARMACY|MOTORS|ELECTRONICS|TEXTILE|WORKS|M\/S|PROP|PROPRIETOR|JOINT|MINOR)\b/i.test(
      title
    )
  );
}

function namesRoughlyMatch(a: string, b: string): boolean {
  const normA = a.toUpperCase().replace(/[^A-Z0-9]/g, "");
  const normB = b.toUpperCase().replace(/[^A-Z0-9]/g, "");
  if (!normA || !normB) return true;
  if (normA === normB || normA.includes(normB) || normB.includes(normA)) return true;

  const setA = tokenizeName(a);
  const setB = tokenizeName(b);
  if (setA.size === 0 || setB.size === 0) return true;
  for (const token of setA) {
    if (setB.has(token)) return true;
  }
  return false;
}

/**
 * Offline banking document validator: detects missing required fields, invalid CNIC/mobile/email,
 * expired or soon-expiring CNICs, exact minor age checks, low-confidence OCR/extraction results,
 * and cross-field conflicts (CNIC Expiry vs Issue Date, Account Title vs Customer Name).
 */
export function validateExtractedFields(
  fields: ExtractedFieldValue[],
  template: SheetTemplate,
  hasTextLayer = true,
  context?: ValidationContext
): FieldValidationIssue[] {
  const issues: FieldValidationIssue[] = [];
  const byKey = new Map<string, ExtractedFieldValue>();
  for (const f of fields) byKey.set(f.key, f);

  const today = startOfDay(context?.today ?? new Date());

  if (!hasTextLayer) {
    issues.push({
      fieldKey: "_document",
      fieldLabel: "Document",
      severity: "error",
      message: "Scanned image PDF has no text layer. Verify fields manually from page view.",
    });
  }

  const ruleMap = new Map(template.fields.map((r) => [r.key, r]));

  const inferredMinorMode = Boolean(
    context?.isMinorMode ||
      /\bminor\b/i.test(byKey.get("account_type")?.value ?? "") ||
      /\bminor\b/i.test(byKey.get("occupation")?.value ?? "")
  );

  for (const f of fields) {
    const val = f.value.trim();
    const rule = ruleMap.get(f.key);

    // Required field missing
    if (!val && rule?.required) {
      issues.push({
        fieldKey: f.key,
        fieldLabel: f.label,
        severity: "warning",
        message: "Required field is empty.",
      });
      continue;
    }

    if (!val) continue;

    // Low confidence warning (excluding user-edited or learned)
    if (
      f.source !== "manual" &&
      f.source !== "learned" &&
      typeof f.confidence === "number" &&
      f.confidence > 0 &&
      f.confidence < 72
    ) {
      issues.push({
        fieldKey: f.key,
        fieldLabel: f.label,
        severity: "warning",
        message: `Low confidence (${f.confidence}%) — verify against PDF.`,
      });
    }

    // CNIC / SNIC validation
    if (f.key === "identity_no" || f.key === "next_of_kin_cnic") {
      const digits = val.replace(/\D/g, "");
      if (digits.length !== 13) {
        issues.push({
          fieldKey: f.key,
          fieldLabel: f.label,
          severity: "error",
          message: `CNIC should have 13 digits (found ${digits.length}).`,
        });
      } else if (!/^\d{5}-\d{7}-\d$/.test(val)) {
        issues.push({
          fieldKey: f.key,
          fieldLabel: f.label,
          severity: "warning",
          message: "Expected CNIC format XXXXX-XXXXXXX-X.",
        });
      }
    }

    // Mobile / Phone check
    if (f.key === "mobile_no" || f.key === "next_of_kin_contact") {
      const digits = val.replace(/\D/g, "");
      const localDigits =
        digits.startsWith("0092") && digits.length === 14
          ? `0${digits.slice(4)}`
          : digits.startsWith("92") && digits.length === 12
          ? `0${digits.slice(2)}`
          : digits;

      if (digits.length < 10 || digits.length > 14) {
        issues.push({
          fieldKey: f.key,
          fieldLabel: f.label,
          severity: "warning",
          message: `Phone number length looks unusual (${digits.length} digits).`,
        });
      } else if (f.key === "mobile_no" && localDigits.length === 11 && !localDigits.startsWith("03")) {
        issues.push({
          fieldKey: f.key,
          fieldLabel: f.label,
          severity: "warning",
          message: "Mobile number usually starts with 03 (11 digits).",
        });
      }
    }

    // Email check
    if (f.type === "email" && !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(val)) {
      issues.push({
        fieldKey: f.key,
        fieldLabel: f.label,
        severity: "error",
        message: "Email format appears invalid.",
      });
    }

    // Date validation (with LIFETIME allowance for CNIC expiry)
    if (f.type === "date" || f.key === "date_of_birth" || f.key === "cnic_issue_date" || f.key === "cnic_expiry_date") {
      if (f.key === "cnic_expiry_date" && isLifetimeKeyword(val)) {
        continue;
      }
      const parsed = parseFlexibleDate(val);
      if (!parsed) {
        issues.push({
          fieldKey: f.key,
          fieldLabel: f.label,
          severity: "warning",
          message: "Date format could not be verified — check day, month, and year.",
        });
      } else if (f.key === "date_of_birth") {
        if (parsed > today) {
          issues.push({
            fieldKey: f.key,
            fieldLabel: f.label,
            severity: "error",
            message: "Date of Birth cannot be in the future.",
          });
        } else {
          const age = computeExactAgeYears(parsed, today);
          if (age < 18) {
            issues.push({
              fieldKey: f.key,
              fieldLabel: f.label,
              severity: inferredMinorMode ? "warning" : "warning",
              message: `Applicant is under 18 (${age} yrs) — verify minor/guardian documents.`,
            });
          } else if (inferredMinorMode && age >= 18) {
            issues.push({
              fieldKey: f.key,
              fieldLabel: f.label,
              severity: "error",
              message: `Applicant is ${age} years old (18+) — verify Minor account status.`,
            });
          }
        }
      } else if (f.key === "cnic_issue_date" && parsed > today) {
        issues.push({
          fieldKey: f.key,
          fieldLabel: f.label,
          severity: "error",
          message: "CNIC Issue Date cannot be in the future.",
        });
      } else if (f.key === "cnic_expiry_date") {
        const expDay = startOfDay(parsed);
        const daysLeft = Math.round((expDay.getTime() - today.getTime()) / 86400000);
        if (daysLeft < 0) {
          issues.push({
            fieldKey: f.key,
            fieldLabel: f.label,
            severity: "error",
            message: `CNIC expired on ${formatDateDMY(expDay)}.`,
          });
        } else if (daysLeft <= 30) {
          issues.push({
            fieldKey: f.key,
            fieldLabel: f.label,
            severity: "warning",
            message:
              daysLeft === 0
                ? "CNIC expires today — verify renewal."
                : `CNIC expires in ${daysLeft} ${daysLeft === 1 ? "day" : "days"} (${formatDateDMY(expDay)}).`,
          });
        }
      }
    }
  }

  // Cross-field conflict: CNIC Issue Date vs Expiry Date
  const issueDt = parseFlexibleDate(byKey.get("cnic_issue_date")?.value ?? "");
  const expiryRaw = byKey.get("cnic_expiry_date")?.value ?? "";
  const expiryDt = isLifetimeKeyword(expiryRaw) ? null : parseFlexibleDate(expiryRaw);
  if (issueDt && expiryDt && expiryDt <= issueDt) {
    issues.push({
      fieldKey: "cnic_expiry_date",
      fieldLabel: byKey.get("cnic_expiry_date")?.label || "CNIC Expiry Date",
      severity: "error",
      message: "CNIC Expiry Date must be after Issue Date.",
    });
  }

  // Cross-field conflict: Account Title vs Customer Name (or shared Joint Title)
  const titleVal = (byKey.get("title_of_account")?.value ?? "").trim();
  const custNameVal = (byKey.get("name_as_per_cnic")?.value ?? "").trim();
  const refTitle = (context?.referenceTitle ?? "").trim();
  if (refTitle && titleVal && !namesRoughlyMatch(titleVal, refTitle)) {
    issues.push({
      fieldKey: "title_of_account",
      fieldLabel: byKey.get("title_of_account")?.label || "Title of Account",
      severity: "warning",
      message: `Account Title does not match shared title ("${refTitle}").`,
    });
  } else if (
    !refTitle &&
    titleVal &&
    custNameVal &&
    /^[\x00-\x7F]+$/.test(titleVal) &&
    /^[\x00-\x7F]+$/.test(custNameVal) &&
    !hasBusinessOrJointHint(titleVal) &&
    !namesRoughlyMatch(titleVal, custNameVal)
  ) {
    issues.push({
      fieldKey: "title_of_account",
      fieldLabel: byKey.get("title_of_account")?.label || "Title of Account",
      severity: "warning",
      message: "Account Title differs from Customer Name — verify spelling or joint/business title.",
    });
  }

  return issues;
}

export function computeAverageConfidence(fields: ExtractedFieldValue[]): number {
  const filled = fields.filter((f) => f.value.trim() !== "");
  if (filled.length === 0) return 0;
  const sum = filled.reduce((acc, f) => {
    if (f.source === "manual" || f.source === "learned") return acc + 100;
    return acc + (f.confidence ?? 80);
  }, 0);
  return Math.round(sum / filled.length);
}

/**
 * Cleans invisible OCR artifacts, curly quotes/dashes, and common Arabic/Urdu glyph inconsistencies
 * while keeping real Urdu script intact.
 */
export function cleanupUrduAndPunctuation(raw: string): string {
  let s = raw
    .replace(/[\u200B-\u200D\uFEFF]/g, "") // zero-width junk
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/[\u2013\u2014]/g, "-")
    .replace(/\u00A0/g, " ");

  const hasUrdu = /[\u0600-\u06FF]/.test(s);
  if (hasUrdu) {
    s = s
      .replace(/\u064A/g, "\u06CC") // Arabic Yeh -> Urdu Yeh (ی)
      .replace(/\u0643/g, "\u06A9") // Arabic Kaf -> Urdu Keheh (ک)
      .replace(/\s+([\u060C\u061B\u061F\u06D4])/g, "$1") // trim space before Urdu punctuation
      .replace(/([\u060C\u061B\u061F\u06D4])([^\s\d])/g, "$1 $2"); // single space after Urdu punctuation
  }

  return s.replace(/\s+/g, " ").trim();
}

function isAddressKey(fieldKey: string): boolean {
  return /(^|_)(present_address|permanent_address|mailing_address|business_address|employer_address|office_address|work_address|workplace_address|address)(_|$)/.test(
    fieldKey.toLowerCase()
  );
}

function isUpperCaseTextKey(fieldKey: string): boolean {
  return (
    fieldKey === "title_of_account" ||
    fieldKey === "name_as_per_cnic" ||
    fieldKey === "father_husband_name" ||
    fieldKey === "mother_name" ||
    fieldKey === "next_of_kin_name" ||
    fieldKey === "place_of_birth" ||
    fieldKey === "city" ||
    fieldKey === "present_city" ||
    fieldKey === "permanent_city" ||
    fieldKey === "nationality" ||
    fieldKey === "country" ||
    fieldKey === "occupation" ||
    fieldKey === "branch_name" ||
    fieldKey === "religion"
  );
}

function isDateKey(fieldKey: string, fieldType?: FieldType): boolean {
  if (fieldType === "date") return true;
  return /(date_of_birth|dob|issue_date|expiry_date|cnic_issue|cnic_expiry|opening_date)/i.test(
    fieldKey
  );
}

/**
 * Normalizes a single banking field value deterministically offline:
 * - Invisible OCR & Urdu glyph/punctuation cleanup
 * - CNIC / SNIC: XXXXX-XXXXXXX-X
 * - Mobile / Phone: Pakistani +92 / 0092 normalized to 03XXXXXXXXX
 * - Dates: standardized to DD-MM-YYYY (preserving LIFETIME)
 * - Names / Titles / Addresses: cleaned punctuation, collapsed spaces & uppercase pure-Latin text (Urdu preserved)
 */
export function normalizeBankingFieldValue(
  fieldKey: string,
  raw: string,
  fieldType?: FieldType
): string {
  const cleaned = cleanupUrduAndPunctuation(raw);
  if (!cleaned) return "";

  if (fieldKey === "identity_no" || fieldKey === "next_of_kin_cnic") {
    const digits = cleaned.replace(/\D/g, "");
    if (digits.length === 13) {
      return `${digits.slice(0, 5)}-${digits.slice(5, 12)}-${digits.slice(12)}`;
    }
    return cleaned;
  }

  if (fieldKey === "account_number") {
    const noSpaces = cleaned.replace(/\s+/g, "");
    return /^[\d-]+$/.test(noSpaces) ? noSpaces.replace(/-/g, "") : cleaned;
  }

  if (fieldKey === "branch_code") {
    return cleaned.replace(/\s+/g, "").toUpperCase();
  }

  if (fieldKey === "mobile_no" || fieldKey === "next_of_kin_contact") {
    let digits = cleaned.replace(/\D/g, "");
    if (digits.startsWith("0092") && digits.length === 14) {
      digits = `0${digits.slice(4)}`;
    } else if (digits.startsWith("92") && digits.length === 12) {
      digits = `0${digits.slice(2)}`;
    }
    return digits.length >= 10 && digits.length <= 11 ? digits : cleaned;
  }

  if (fieldKey === "gender") {
    const lower = cleaned.toLowerCase();
    if (lower === "m" || lower === "male") return "MALE";
    if (lower === "f" || lower === "female") return "FEMALE";
    return cleaned;
  }

  if (isDateKey(fieldKey, fieldType)) {
    if (fieldKey === "cnic_expiry_date" && isLifetimeKeyword(cleaned)) {
      return "LIFETIME";
    }
    const parsed = parseFlexibleDate(cleaned);
    if (parsed) {
      return formatDateDMY(parsed);
    }
    return cleaned;
  }

  if (isAddressKey(fieldKey)) {
    let addr = cleaned
      .replace(/\s*,\s*/g, ", ")
      .replace(/,{2,}/g, ",")
      .replace(/\s*\/\s*/g, "/")
      .replace(/,\s*$/, "")
      .replace(/\s+/g, " ")
      .trim();
    if (/^[\x00-\x7F]+$/.test(addr)) {
      addr = addr.toUpperCase();
    }
    return addr;
  }

  if (isUpperCaseTextKey(fieldKey)) {
    if (/^[\x00-\x7F]+$/.test(cleaned)) {
      return cleaned.toUpperCase();
    }
    return cleaned;
  }

  return cleaned;
}

/**
 * Returns normalized duplicate-check tokens (Account#, CNIC, Invoice#) for a record.
 */
export function getDuplicateSignatures(values: Record<string, string>): string[] {
  const keys = ["account_number", "identity_no", "invoice_no"];
  const sigs: string[] = [];
  for (const k of keys) {
    const raw = (values[k] ?? "").trim();
    if (!raw) continue;
    const norm = raw.replace(/[^a-zA-Z0-9]/g, "").toUpperCase();
    if (norm.length >= 5) {
      sigs.push(`${k}:${norm}`);
    }
  }
  return sigs;
}

/**
 * Splits combined banking branch strings into strictly separate code and name parts.
 * Examples:
 * - "0452 - Layyah Main Branch" -> { code: "0452", name: "Layyah Main Branch" }
 * - "BR-0452: Layyah Main"       -> { code: "0452", name: "Layyah Main" }
 * - "0452 / Main Road Layyah"   -> { code: "0452", name: "Main Road Layyah" }
 * - "Layyah Main Branch (0452)" -> { code: "0452", name: "Layyah Main Branch" }
 * - "0452 Layyah Main Branch"   -> { code: "0452", name: "Layyah Main Branch" }
 * - "0452"                      -> { code: "0452", name: "" }
 * - "Layyah Main Branch"        -> { code: "", name: "Layyah Main Branch" }
 */
export function splitBranchCodeAndName(raw: string): { code: string; name: string } {
  const s = (raw ?? "")
    .replace(/\r?\n+/g, " ")
    .replace(/\u00A0/g, " ")
    .replace(/[\u2013\u2014]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
  if (!s) return { code: "", name: "" };

  // Strip optional leading "Branch:" / "Br:" / "Opening Branch:" label prefix
  const cleaned = s.replace(/^(?:opening\s+)?(?:branch|br\.?)\s*(?:code\s*(?:&|and|\/)\s*name)?\s*[:\-]?\s*/i, "").trim();
  if (!cleaned) return { code: "", name: "" };

  // Explicit inline pair: "Code: 0452 | Name: Layyah Main" or "0452 Branch Name: Layyah Main"
  const inlineCodeName = cleaned.match(
    /(?:br(?:anch)?\.?\s*code|code)\s*[:\-]?\s*([A-Z]{0,3}\d{2,6})\s*[,;|/–\-]?\s*(?:br(?:anch)?\.?\s*name|name)\s*[:\-]?\s*(.+)$/i
  );
  if (inlineCodeName) {
    return {
      code: inlineCodeName[1].replace(/^(?:BR|CD)-?/i, "").trim(),
      name: inlineCodeName[2].trim(),
    };
  }
  const inlineNameCode = cleaned.match(
    /(?:br(?:anch)?\.?\s*name|name)\s*[:\-]?\s*(.+?)\s*[,;|/–\-]?\s*(?:br(?:anch)?\.?\s*code|code)\s*[:\-]?\s*([A-Z]{0,3}\d{2,6})$/i
  );
  if (inlineNameCode) {
    return {
      code: inlineNameCode[2].replace(/^(?:BR|CD)-?/i, "").trim(),
      name: inlineNameCode[1].replace(/[,;|/\-\s]+$/g, "").trim(),
    };
  }

  // Pattern 1: Pure code ("0452", "1001", "BR-0452", "0452-A")
  const pureCode = cleaned.match(/^(?:br(?:anch)?\.?\s*[-:]?\s*)?(\d{2,6}[A-Za-z]?)$/i);
  if (pureCode) {
    return { code: pureCode[1].toUpperCase(), name: "" };
  }

  // Pattern 2: Leading code + delimiter + name ("0452 - Layyah Main", "BR-0452: Layyah", "0452/Layyah", "0452, Layyah")
  const leadDelim = cleaned.match(/^(?:br(?:anch)?\.?\s*[-:]?\s*)?(\d{2,6}[A-Za-z]?)\s*(?:[-:/|,]+)\s*(.+)$/i);
  if (leadDelim && /[A-Za-z\u0600-\u06FF]{2,}/.test(leadDelim[2])) {
    return {
      code: leadDelim[1].toUpperCase(),
      name: leadDelim[2].replace(/^[-:/|,\s]+|[-:/|,\s]+$/g, "").trim(),
    };
  }

  // Pattern 3: Name + parenthesized code ("Layyah Main Branch (0452)" or "Layyah Main (BR-0452)")
  const parenTrail = cleaned.match(/^(.+?)\s*\(\s*(?:br(?:anch)?\.?\s*(?:code)?\s*[:\-]?\s*)?(\d{2,6}[A-Za-z]?)\s*\)$/i);
  if (parenTrail && /[A-Za-z\u0600-\u06FF]{2,}/.test(parenTrail[1])) {
    return {
      code: parenTrail[2].toUpperCase(),
      name: parenTrail[1].replace(/[-:/|,\s]+$/g, "").trim(),
    };
  }

  // Pattern 4: Parenthesized leading code + name ("(0452) Layyah Main Branch")
  const parenLead = cleaned.match(/^\(\s*(?:br(?:anch)?\.?\s*(?:code)?\s*[:\-]?\s*)?(\d{2,6}[A-Za-z]?)\s*\)\s*[-:/|,]?\s*(.+)$/i);
  if (parenLead && /[A-Za-z\u0600-\u06FF]{2,}/.test(parenLead[2])) {
    return {
      code: parenLead[1].toUpperCase(),
      name: parenLead[2].replace(/^[-:/|,\s]+|[-:/|,\s]+$/g, "").trim(),
    };
  }

  // Pattern 5: Name + delimiter + trailing code ("Layyah Main Branch - 0452")
  const trailDelim = cleaned.match(/^(.+?)\s*(?:[-:/|,]+)\s*(?:br(?:anch)?\.?\s*[-:]?\s*)?(\d{2,6}[A-Za-z]?)$/i);
  if (trailDelim && /[A-Za-z\u0600-\u06FF]{2,}/.test(trailDelim[1])) {
    return {
      code: trailDelim[2].toUpperCase(),
      name: trailDelim[1].replace(/[-:/|,\s]+$/g, "").trim(),
    };
  }

  // Pattern 6: Leading code + space + name ("0452 Layyah Main Branch")
  const leadSpace = cleaned.match(/^(\d{2,6})\s+([A-Za-z\u0600-\u06FF].{2,})$/);
  if (leadSpace && !/^(road|rd|street|st|phase|sector|block|blk|plot|shop|house|chowk|colony|plaza|floor)\b/i.test(leadSpace[2])) {
    return {
      code: leadSpace[1].toUpperCase(),
      name: leadSpace[2].trim(),
    };
  }

  // Pattern 7: Name + space + trailing 3-6 digit code ("Layyah Main Branch 0452")
  const trailSpace = cleaned.match(/^([A-Za-z\u0600-\u06FF].{2,}?)\s+(\d{3,6})$/);
  if (trailSpace) {
    return {
      code: trailSpace[2].toUpperCase(),
      name: trailSpace[1].trim(),
    };
  }

  // Fallback: pure branch name with no embedded code
  return { code: "", name: cleaned };
}

export function isPureBranchCode(raw: string): boolean {
  const s = (raw ?? "").trim();
  if (!s) return false;
  return /^(?:br(?:anch)?\.?\s*[-:]?\s*)?\d{2,6}[A-Za-z]?$/i.test(s);
}

export function hasCombinedBranchCodeAndName(raw: string): boolean {
  const { code, name } = splitBranchCodeAndName(raw);
  return Boolean(code && name);
}

