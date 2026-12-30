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

  // Pattern 6: Leading code + space + name ("0452 Layyah Main Branch", "1894 CHOWK AZAM")
  const leadSpace = cleaned.match(/^(\d{2,6}[A-Za-z]?)\s+([A-Za-z\u0600-\u06FF].{2,})$/);
  if (leadSpace) {
    const rest = leadSpace[2].trim();
    const isPureStreetAddr =
      /^(road|rd\.?|street|st\.?|phase|sector|block|blk|plot|shop|house|colony|plaza|floor|chak|ward)\b/i.test(rest) &&
      leadSpace[1].length < 4;
    if (!isPureStreetAddr) {
      return {
        code: leadSpace[1].toUpperCase(),
        name: rest.replace(/^(?:branch|br\.?)\s*[:\-]?\s*/i, "").trim() || rest,
      };
    }
  }

  // Pattern 7: Name + branch/code keyword + trailing code ("CHOWK AZAM BR 1894", "CHOWK AZAM BRANCH CODE 1894")
  const midKeywordTrail = cleaned.match(
    /^([A-Za-z\u0600-\u06FF].{2,}?)\s+(?:opening\s+)?(?:branch|br\.?)\s*(?:code|cd|no\.?|#)?\s*[:\-]?\s*(\d{2,6}[A-Za-z]?)$/i
  );
  if (midKeywordTrail) {
    return {
      code: midKeywordTrail[2].toUpperCase(),
      name: midKeywordTrail[1].replace(/[-:/|,\s]+$/g, "").trim(),
    };
  }

  // Pattern 8: Name + space + trailing 3-6 digit code ("Layyah Main Branch 0452", "CHOWK AZAM 1894")
  const trailSpace = cleaned.match(/^([A-Za-z\u0600-\u06FF].{2,}?)\s+(\d{3,6}[A-Za-z]?)$/);
  if (trailSpace) {
    return {
      code: trailSpace[2].toUpperCase(),
      name: trailSpace[1].replace(/[-:/|,\s]+$/g, "").trim(),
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

export function cleanAddressText(value: string): string {
  return String(value ?? "")
    .replace(/_x000[da]_/gi, " ")
    .replace(/\r?\n+/g, " ")
    .replace(/\s{2,}/g, " ")
    .replace(/\s*,\s*,+/g, ",")
    .trim();
}

const ADMIN_BOUNDARY_RE =
  /(?:,\s*|\s*\/\s*|\s*\(\s*|\s+)(?=(?:tehsil|teh\.?|taluka|sub[\s-]*div(?:ision)?|distt\.?|district|dist\.?|zila|division|div\.?|تحصیل|ضلع)\b)/i;

const SECONDARY_ADDR_BOUNDARY_RE =
  /(?:,\s*|\s*\/\s*|\s+)(?=(?:p\.?\s*o\.?\b|post\s*office\b|via\b|city\b|province\b|punjab\b|sindh\b|kpk\b|balochistan\b|azad\s+kashmir\b|gilgit\b))/i;

const PAKI_ADMIN_TAIL_TOKEN_RE =
  /^(?:chowk\s+azam|karor\s+lal\s+esan|karor|fateh\s*pur|kot\s+sultan|chaubara|layyah|leiah|kot\s+addu|muzaffargarh|m\.?\s*garh|dera\s+ghazi\s+khan|d\.?\s*g\.?\s*khan|taunsa|jampur|rajanpur|multan|shujabad|jalalpur\s+pirwala|khanewal|kabirwala|jahanian|mian\s+channu|vehari|burewala|mailsi|bahawalpur|ahmadpur\s+east|hasilpur|yazman|bahawalnagar|chishtian|haroonabad|fort\s+abbas|minchinabad|rahim\s+yar\s+khan|ryk|sadiqabad|khanpur|liaquatpur|bhakkar|darya\s+khan|kalur\s+kot|mankera|mianwali|isa\s+khel|piplan|jhang|shorkot|ahmadpur\s+sial|chiniot|bhawana|lalian|sargodha|bhalwal|sahiwal|shahpur|sillanwali|kot\s+momin|khushab|quaidabad|noorpur\s+thal|faisalabad|jaranwala|samundri|tandlianwala|chak\s+jhumra|toba\s+tek\s+singh|tts|gojra|kamalia|pir\s+mahal|lahore|kasur|chunian|pattoki|okara|depalpur|renal[a]\s+khurd|pakpattan|arifwala|sheikhupura|firozewala|muridke|nankana\s+sahib|shahkot|sangla\s+hill|gujranwala|kamoke|wazirabad|nowshera\s+virkan|hafizabad|pindi\s+bhattian|gujrat|kharian|sarai\s+alamgir|mandi\s+bahauddin|malakwal|phalia|sialkot|daska|pasrur|sambrial|narowal|shakargarh|zafarwal|rawalpindi|gujar\s+khan|taxila|kahuta|murree|islamabad|chakwal|talagang|jhelum|pind\s+dadan\s+khan|sohawa|attock|fateh\s+jang|hassan\s+abdal|pindi\s+gheb|peshawar|charsadda|mardan|nowshera|swabi|kohat|karak|hangu|bannu|lakki\s+marwat|dera\s+ismail\s+khan|d\.?\s*i\.?\s*khan|tank|abbottabad|mansehra|haripur|swat|mingora|buner|dir|chitral|shangla|quetta|zhob|loralai|sibi|nasirabad|khuzdar|turbat|gwadar|chaman|karachi|hyderabad|sukkur|larkana|nawabshah|shaheed\s+benazirabad|mirpurkhas|sanghar|thatta|badin|jacobabad|shikarpur|khairpur|ghotki|dadu|jamshoro|umerkot|tharparkar|mirpur|muzaffarabad|rawalkot|kotli|skardu|gilgit|punjab|sindh|kpk|khyber\s+pakhtunkhwa|balochistan|pakistan|\d{5})$/i;

const NON_PRESENT_ADDR_LABEL_RE =
  /\b(business|bus\.?|company|firm|shop|store|office|work|workplace|employer|factory|commercial|proprietor|permanent|perm\.?|native|branch|bank|registered)\b/i;

export function isPresentAddressLine1Label(label: string): boolean {
  const norm = (label ?? "").replace(/[\s\u00A0]+/g, " ").trim().toLowerCase();
  if (!norm || NON_PRESENT_ADDR_LABEL_RE.test(norm)) return false;
  return (
    /\b(?:current|present|residential|res\.?|mailing|correspondence)?\s*(?:address|adress)\s*(?:line\s*)?(?:\(\s*1\s*\)|[-_\s]*1)\b/i.test(
      norm
    ) || /^address[_\s-]*1$/i.test(norm)
  );
}

export function isPresentAddressLine2Label(label: string): boolean {
  const norm = (label ?? "").replace(/[\s\u00A0]+/g, " ").trim().toLowerCase();
  if (!norm || NON_PRESENT_ADDR_LABEL_RE.test(norm)) return false;
  return (
    /\b(?:current|present|residential|res\.?|mailing|correspondence)?\s*(?:address|adress)\s*(?:line\s*)?(?:\(\s*2\s*\)|[-_\s]*2)\b/i.test(
      norm
    ) ||
    /^address[_\s-]*2$/i.test(norm) ||
    /\btehsil\s*(?:\/|&|and|,|\s)+\s*(?:dist(?:t|rict)?\.?|zila)\b/i.test(norm)
  );
}

export function isAccountTitleLabel(label: string): boolean {
  const norm = (label ?? "").replace(/[\s\u00A0]+/g, " ").trim().toLowerCase();
  if (!norm) return false;
  if (/\b(job\s+title|opening|opened|date|dated|number|num|no\.?|branch|iban|swift|bic|officer)\b/i.test(norm)) {
    return false;
  }
  return /\b(title\s+of\s+(the\s+)?(account|a\/?c|acct)|account\s+title|a\/?c\s+title|act\s+title|acct\.?\s+title|title\s*\/\s*(account\s*)?name|name\s*\/\s*title)\b|^title\s*[:\-]?$/i.test(
    norm
  );
}

export function isOpeningDateLabel(label: string): boolean {
  const norm = (label ?? "").replace(/[\s\u00A0]+/g, " ").trim().toLowerCase();
  if (!norm) return false;
  if (/\b(dob|birth|issue|issuance|expiry|expir|valid|cnic|nic|id\s*card|opening\s+branch|branch|title|holder|officer|manager|name)\b/i.test(norm)) {
    return false;
  }
  return /\b(account\s+opening\s+date|a\/?c\s+opening\s+date|acct\.?\s+opening\s+date|date\s+of\s+(account\s+|a\/?c\s+)?opening|opening\s+date|open\s+date|opened\s+(on|date)|account\s+open(ed)?\s+date|a\/?c\s+open(ed)?\s+date|date\s+op\.?)\b/i.test(
    norm
  );
}

function findPakistaniAdminTailStart(clean: string): number {
  const tokens: { start: number; text: string }[] = [];
  const wordRe = /[^\s,;/()]+/g;
  let wm: RegExpExecArray | null;
  while ((wm = wordRe.exec(clean)) !== null) {
    tokens.push({ start: wm.index, text: wm[0].replace(/^[.,;:/()-]+|[.,;:/()-]+$/g, "") });
  }
  if (tokens.length < 2) return -1;

  // Walk backwards across tokens matching multi-word or single-word Pakistani cities/tehsils/districts
  let tailStartIdx = -1;
  let i = tokens.length - 1;
  while (i >= 1) {
    // Skip trailing numeric postal code or punctuation tokens when testing tail
    const single = tokens[i].text;
    const pair = i >= 2 ? `${tokens[i - 1].text} ${tokens[i].text}` : "";
    const triple = i >= 3 ? `${tokens[i - 2].text} ${tokens[i - 1].text} ${tokens[i].text}` : "";

    if (triple && PAKI_ADMIN_TAIL_TOKEN_RE.test(triple) && tokens[i - 2].start >= 8) {
      tailStartIdx = tokens[i - 2].start;
      i -= 3;
      continue;
    }
    if (pair && PAKI_ADMIN_TAIL_TOKEN_RE.test(pair) && tokens[i - 1].start >= 8) {
      tailStartIdx = tokens[i - 1].start;
      i -= 2;
      continue;
    }
    if (single && PAKI_ADMIN_TAIL_TOKEN_RE.test(single) && tokens[i].start >= 8) {
      tailStartIdx = tokens[i].start;
      i -= 1;
      continue;
    }
    break;
  }

  return tailStartIdx;
}

/**
 * Splits a single-line PDF address (preferring Current/Present Address) into
 * Address Line 1 (street/chak/mohallah/locality) and Address Line 2 (Tehsil/District/City).
 * Recognizes Pakistani administrative boundaries first (TEHSIL, TEH, DISTT, DISTRICT, DIST),
 * then city/tehsil tails (e.g. CHOWK AZAM LAYYAH), then commas, then balanced word split when
 * `forceTwoLines` is requested.
 */
export function splitAddressIntoTwoLines(
  raw: string,
  maxLine1Len = 52,
  forceTwoLines = false
): [string, string] {
  const clean = cleanAddressText(raw);
  if (!clean) return ["", ""];

  const cleanPair = (l1Raw: string, l2Raw: string): [string, string] => {
    const line1 = l1Raw.replace(/[,;\/\s(]+$/, "").trim();
    let line2 = l2Raw.replace(/^[,;\/\s)]+/, "").trim();
    if (line2.startsWith("(") && line2.endsWith(")")) {
      line2 = line2.slice(1, -1).trim();
    } else if (line2.startsWith("(") && !line2.includes(")")) {
      line2 = line2.slice(1).trim();
    }
    return [line1, line2];
  };

  // 1. Prefer splitting cleanly right before Tehsil / Teh / Distt / District / Zila
  const adminMatch = ADMIN_BOUNDARY_RE.exec(clean);
  if (adminMatch && adminMatch.index >= 5) {
    const [line1, line2] = cleanPair(clean.slice(0, adminMatch.index), clean.slice(adminMatch.index));
    if (line1 && line2 && line1.length <= Math.max(maxLine1Len + 20, 72)) {
      return [line1, line2];
    }
  }

  // 2. P.O. / Post Office / Province boundaries
  const secMatch = SECONDARY_ADDR_BOUNDARY_RE.exec(clean);
  if (secMatch && secMatch.index >= 8 && (forceTwoLines || clean.length > maxLine1Len || secMatch.index <= maxLine1Len + 14)) {
    const [line1, line2] = cleanPair(clean.slice(0, secMatch.index), clean.slice(secMatch.index));
    if (line1 && line2) return [line1, line2];
  }

  // 3. Recognized Pakistani Tehsil / District / City tail (e.g. "CHAK NO 286 TDA CHOWK AZAM LAYYAH")
  const tailStart = findPakistaniAdminTailStart(clean);
  if (tailStart >= 8) {
    const [line1, line2] = cleanPair(clean.slice(0, tailStart), clean.slice(tailStart));
    if (line1.length >= 6 && line2.length >= 4 && line1.length <= Math.max(maxLine1Len + 20, 72)) {
      return [line1, line2];
    }
  }

  // 4. Clean comma boundary even on compact addresses when commas separate street & city/area
  if (clean.includes(",")) {
    const commaPositions: number[] = [];
    for (let idx = 0; idx < clean.length; idx++) {
      if (clean[idx] === ",") commaPositions.push(idx);
    }
    // Prefer splitting before the last 1 or 2 clauses while respecting maxLine1Len
    for (let k = commaPositions.length - 1; k >= 0; k--) {
      const pos = commaPositions[k];
      const [l1, l2] = cleanPair(clean.slice(0, pos), clean.slice(pos + 1));
      if (l1.length >= 8 && l2.length >= 4 && l1.length <= maxLine1Len + 8) {
        return [l1, l2];
      }
    }
  }

  if (!forceTwoLines && clean.length <= maxLine1Len) return [clean, ""];

  // 5. Fallback for explicit 2-line split or long addresses (> maxLine1Len): balanced word split
  const words = clean.split(/\s+/).filter(Boolean);
  if (clean.length <= maxLine1Len && words.length < 3 && clean.length < 16) {
    return [clean, ""];
  }

  const targetMid = Math.min(maxLine1Len, Math.max(12, Math.round(clean.length * 0.58)));
  let splitIdx = -1;
  const searchUpper = Math.min(clean.length - 4, Math.max(maxLine1Len + 8, 58));

  const lastSpaceBefore = clean.lastIndexOf(" ", targetMid);
  if (lastSpaceBefore >= 8) {
    splitIdx = lastSpaceBefore;
  } else {
    const nextSpaceAfter = clean.indexOf(" ", 8);
    if (nextSpaceAfter !== -1 && nextSpaceAfter <= searchUpper) {
      splitIdx = nextSpaceAfter;
    }
  }
  if (splitIdx === -1) {
    if (!forceTwoLines && clean.length <= maxLine1Len) return [clean, ""];
    splitIdx = Math.min(clean.length - 1, maxLine1Len);
  }

  const [line1, line2] = cleanPair(clean.slice(0, splitIdx), clean.slice(splitIdx));
  return line2 ? [line1, line2] : [clean, ""];
}

export const BARE_OCCUPATION_RE =
  /^(labour|labor|salaried|salary|services?|business|self[\s-]*employed|farmer|agriculture|student|house\s*wife|housewife|unemployed|pensioner|retired|private|govt|government|employee|shopkeeper|driver|mason|tailor|mechanic|electrician|plumber|carpenter|guard|peon|clerk|teacher|doctor|engineer|none|nil|n\/?a)$/i;

export const UNDERTAKING_BOILERPLATE_RE =
  /\b(i\s*\/?\s*we\s+hereby\s+(undertake|declare|confirm|agree|solemnly)|hereby\s+undertake\s+that|terms\s+and\s+conditions)\b/i;

const SHARED_SS_CARD_EXCLUSIVE_KEYS = new Set([
  "ss_card_mechanism",
  "ss_card_provided",
]);

const SHARED_FORBIDDEN_DESIGNATION_VALUES =
  /^(single|joint|either\s*or\s*survivor|eos|married|divorced|widowed|current\s*account|saving\s*account|savings?\s*account|yes|no|male|female|muslim|christian|non-?muslim|placed\s+a\s+thumb.*|i\s+am\s+myself.*|n\/?a|none|nil|-+)$/i;

const SHARED_FORBIDDEN_DESIGNATION_LABELS =
  /(operating\s+instructions?|mode\s+of\s+operation|mandate|account\s+type|marital\s+status|ss\s+card|specimen\s+signature)/i;

const SHARED_STRICT_EXPLICIT_LABEL_KEYS: Record<string, RegExp> = {
  next_of_kin_name: /(next\s*of\s*kin|\bnok\b|nominee|waris|kin\s*name|emergency\s*contact|وارث)/i,
  next_of_kin_cnic: /(next\s*of\s*kin|\bnok\b|nominee|waris|وارث)/i,
  next_of_kin_relation: /\b(relat|relation|relationship|rishta)\b/i,
  next_of_kin_contact: /(next\s*of\s*kin|\bnok\b|nominee|waris|emergency\s*contact|وارث)/i,
  employer_name: /(employer|business|company|firm|shop|organization|organisation|office\s*name|آجر|ادارہ|کاروبار)/i,
  country_of_birth: /\bcountry\b.*\bbirth\b|\bbirth\s*country\b|\bcob\b|ملک\s*پیدائش/i,
  country_of_residence: /\bcountry\b.*\b(residen\w*|stay|tax\s*res\w*)\b|\b(residen\w*|stay|tax\s*res\w*)\s*country\b|\bjurisdiction\s+of\s+(?:tax\s+)?residence\b|\bcrs\s+country\b|رہائش\s*کا\s*ملک/i,
  cnic_issue_date: /(issue|issued|issuance|\bdoi\b|\bd\.o\.i\.?\b|id\s*issue|تاریخ\s*اجراء|اجراء)/i,
  cnic_expiry_date: /(expir|\bexp\b|valid\s*(?:till|upto|until)|validity|\bdoe\b|\bd\.o\.e\.?\b|id\s*exp|تاریخ\s*تنسیخ|میعاد)/i,
  date_of_birth: /(date\s*of\s*birth|\bd\.?\s*o\.?\s*b\.?\b|birth\s*date|birthday|پیدائش)/i,
  gender: /\b(gender|sex|jins)\b|جنس/i,
  religion: /\b(religion|faith|mazhab|sect)\b|مذہب/i,
  currency: /\b(currency|ccy|curr|denomination|monetary)\b|کرنسی/i,
  residence_status: /\b(residen\w*\s+status|residency|resident\s+type|r\.?\s*status|residential\s+status)\b|رہائشی\s*حیثیت/i,
  branch_code: /(branch|br\.?)\s*(code|cd|no\.?|number|#)|برانچ\s*کوڈ|^(?:opening\s+)?(?:branch|br\.?)(?:\s*(?:\/|\-)?\s*برانچ)?(?:\s*(?:code\s*(?:&|and|\/)\s*name|name\s*(?:&|and|\/)\s*code|details?))?$/i,
  branch_name: /(branch|br\.?)\s*name|opening\s+branch|name\s+of\s+branch|برانچ\s*کا\s*نام|^(?:opening\s+)?(?:branch|br\.?)(?:\s*(?:\/|\-)?\s*برانچ)?(?:\s*(?:code\s*(?:&|and|\/)\s*name|name\s*(?:&|and|\/)\s*code|details?))?$/i,
  alternate_mobile_no: /\b(other|alternate|alt|secondary|additional|2nd|second|extra)\b/i,
  residence_phone: /\b(residence|res\.?|home|landline|ptcl)\b/i,
  office_phone: /\b(office|work|off\.?|business)\b/i,
  funds_from: /\bfunds?\s+from\b/i,
  public_servant_bs_grade: /\b(bs|bps|grade|pay\s*scale|servant)\b/i,
  employee_no: /\b(employee|cmc|service)\s*(no|num|number|#)?\b/i,
  present_department: /\b(present\s+dept|posting|present\s+department)\b/i,
};

const SHARED_BANK_SUPPORT_EMAIL_RE =
  /(?:complaints?|helpdesk|support|info|noreply|no-reply|customercare|feedback|careers?|service|hr|alert|nbp\.com\.pk|hbl\.com|ubldigital\.com|mcb\.com\.pk|abl\.com|meezanbank\.com|bankalfalah\.com)/i;

export function isPairAllowedForRule(
  ruleKey: string,
  pairLabel: string,
  pairValue: string,
  pairSection: string,
  ruleLabel = ""
): boolean {
  const fk = (ruleKey || "").toLowerCase();
  const isSigCard = /SIGNATURE\s+CARD/i.test(pairSection || "");
  const labelClean = (pairLabel || "").replace(/[:\s]+$/g, "").trim();
  const labelLow = labelClean.toLowerCase();
  const secLow = (pairSection || "").toLowerCase();
  const ruleDescriptor = `${fk} ${ruleLabel}`.toLowerCase();

  // Globally reject Undertakings / Declarations / Disclaimer boilerplate from every data field
  if (
    /\b(undertaking|undertakings|declaration|declarations|terms\s+and\s+conditions|disclaimer|specimen\s+signature)\b/i.test(
      labelClean
    ) &&
    !/\b(undertaking|declaration)\b/i.test(ruleDescriptor)
  ) {
    return false;
  }
  if (pairValue && UNDERTAKING_BOILERPLATE_RE.test(pairValue)) {
    return false;
  }

  // Strict Remitter / Remittance isolation (never mix with primary applicant Customer fields)
  const isRemitterRule =
    /^(remitter_|remittance_)/.test(fk) ||
    /\b(remitter|remittance|e[\s-]*remit|sender)\b/.test(ruleDescriptor);
  const pairIsRemitCtx =
    /\b(remitter|remittance|e[\s-]*remit|sender)\b/i.test(labelLow) ||
    /\b(remit|remittance|remitter|e[\s-]*remit|sender)\b/i.test(secLow);

  if (isRemitterRule) {
    if (!pairIsRemitCtx) return false;
    if (/\b(relat|rishta)\b/.test(ruleDescriptor)) {
      if (!/\b(relat|rishta)\b/i.test(labelLow) || /\b(name|cnic|address|country|mob|phone|contact)\b/i.test(labelLow)) {
        return false;
      }
    } else if (/\bcountry\b/.test(ruleDescriptor)) {
      if (!/\bcountry\b/i.test(labelLow) || /\b(nationality|citizenship)\b/i.test(labelLow)) {
        return false;
      }
    } else if (/\b(cnic|nic|snic)\b/.test(ruleDescriptor) || fk === "excel_cnic") {
      if (!/\b(cnic|nic|snic|id)\b/i.test(labelLow)) return false;
    } else if (/\b(address|adress|addr)\b/.test(ruleDescriptor) || fk === "excel_address") {
      if (!/\b(address|adress|addr)\b/i.test(labelLow)) return false;
    } else if (/\b(contact|mobile|phone)\b/.test(ruleDescriptor)) {
      if (!/\b(mob|phone|cell|contact|tel)\b/i.test(labelLow)) return false;
    } else if (/\bname\b/.test(ruleDescriptor) || fk === "remitter_name") {
      if (/\b(cnic|nic|address|adress|relat|rishta|country|mob|phone|contact)\b/i.test(labelLow)) {
        return false;
      }
      if (!/\b(name|remitter|sender)\b/i.test(labelLow)) return false;
    }
  } else if (/\b(remitter|remittance|e[\s-]*remit|sender\s+name)\b/i.test(labelLow)) {
    return false;
  }

  // Strict Funds Provider / Funds From isolation (never mix with Customer CNIC, Name, Father Name, or Source of Income)
  const isProviderRule =
    /^(funds_provider_|funds_from$)/.test(fk) ||
    /\b(funds?\s*provider|in\s+capacity\s+of|funds?\s+from)\b/.test(ruleDescriptor);
  const pairIsProviderCtx =
    /\b(funds?\s*provider|provider|funds?\s+from|in\s+capacity\s+of|beneficial\s*owner|third\s*party|guardian)\b/i.test(
      labelLow
    ) ||
    /\b(funds?\s*provider|provider|beneficial\s*owner|third\s*party|minor|dependent|guardian)\b/i.test(
      secLow
    );

  if (isProviderRule) {
    if (!pairIsProviderCtx) return false;
    if (fk === "funds_from" || /\bfunds?\s+from\b/.test(ruleDescriptor)) {
      if (!/\bfunds?\s+from\b/i.test(labelLow)) return false;
    } else if (fk.includes("capacity") || /\bcapacity\b/.test(ruleDescriptor)) {
      if (!/\b(capacity|relat|rishta)\b/i.test(labelLow)) return false;
    } else if (fk === "funds_provider_relation") {
      if (!/\b(relat|relation|relationship|rishta)\b/i.test(labelLow)) return false;
      if (/\b(next\s*of\s*kin|nok|nominee|waris)\b/i.test(`${labelLow} ${secLow}`)) return false;
    } else if (fk.includes("cnic")) {
      if (!/\b(cnic|nic|snic|id)\b/i.test(labelLow)) return false;
    } else if (fk.includes("father")) {
      if (!/\b(father|husband|walid|shohar)\b/i.test(labelLow)) return false;
    } else if (fk.includes("address")) {
      if (!/\b(address|adress|addr)\b/i.test(labelLow)) return false;
    } else if (fk.includes("mobile") || fk.includes("phone") || fk.includes("contact")) {
      if (!/\b(mob|phone|cell|contact|tel)\b/i.test(labelLow)) return false;
    } else if (fk.includes("name")) {
      if (/\b(cnic|nic|father|husband|address|adress|capacity|funds?\s+from|mob|phone|contact)\b/i.test(labelLow)) {
        return false;
      }
      if (!/\b(name|provider)\b/i.test(labelLow)) return false;
    }
  } else if (
    /\b(funds?\s*provider|in\s+capacity\s+of|funds?\s+from)\b/i.test(`${labelLow} ${secLow}`)
  ) {
    return false;
  }

  // Never allow Designation to come from Specimen Signature Card or Operating Instructions / "Single"
  if (fk === "designation") {
    if (isSigCard) return false;
    if (SHARED_FORBIDDEN_DESIGNATION_LABELS.test(pairLabel)) return false;
    if (pairValue && SHARED_FORBIDDEN_DESIGNATION_VALUES.test(pairValue.trim())) return false;
  }

  // Strict explicit-label requirement for Next of Kin, Employer Name, CNIC dates, DOB, Gender, Phones, Branch Code/Name
  const reqRe = SHARED_STRICT_EXPLICIT_LABEL_KEYS[fk];
  if (reqRe && !reqRe.test(labelClean)) {
    return false;
  }
  if (fk === "next_of_kin_name" && /\b(relat|relation|relationship|rishta|cnic|nic|contact|mob|phone|address)\b/i.test(labelLow)) {
    return false;
  }
  if (fk === "next_of_kin_relation") {
    if (/\b(name|cnic|nic|contact|mob|phone|address)\b/i.test(labelLow)) return false;
    if (/\b(remit|remitter|sender|provider)\b/i.test(`${labelLow} ${secLow}`)) return false;
  }
  if (fk === "next_of_kin_cnic" && !/\b(cnic|nic|snic|id)\b/i.test(labelLow)) {
    return false;
  }
  if (fk === "next_of_kin_contact" && (/\bname\b/i.test(labelLow) || !/\b(mob|phone|cell|contact|tel|no|number)\b/i.test(labelLow))) {
    return false;
  }
  if (fk === "mobile_no" && /\b(other|alternate|alt|secondary|additional|2nd|second|extra|residence|res\.?|home|office|work|off\.?|nok|kin|nominee|provider|remitter|fax)\b/i.test(labelLow)) {
    return false;
  }
  if (fk === "nationality" && (/\b(remit|remitter|sender|sending|residence|birth)\b/i.test(`${labelLow} ${secLow}`) || /^country$/i.test(labelLow))) {
    return false;
  }
  if (fk === "place_of_birth" && /\bcountry\b/i.test(labelLow)) {
    return false;
  }
  if (fk === "residence_status") {
    if (/\b(country|address|adress|addr|street|city|postal|mailing|pata|پتہ)\b/i.test(labelLow)) return false;
    if (pairValue) {
      const pv = pairValue.trim();
      if (/^(p\.?\s*o\.?|po\s*box|\d+)$/i.test(pv)) return false;
    }
  }
  if (fk === "religion") {
    if (/\b(expected|credit|debit|transaction|transactions|turnover|count|limit|amount|income|salary|address|phone|cnic|date)\b/i.test(labelLow)) {
      return false;
    }
    if (pairValue && /\d/.test(pairValue)) return false;
  }
  if (
    (fk === "monthly_income" ||
      fk === "expected_monthly_debit" ||
      fk === "expected_monthly_credit" ||
      (/\b(turnover|income|salary|amount)\b/.test(ruleDescriptor) && !/\b(transactions?|txns?|count|no\.?\s+of)\b/.test(ruleDescriptor))) &&
    (/\b(?:no\.?|number|count)\s+of\s+(?:credit|debit|cr\.?|dr\.?|txn|txns|transactions?)\b/i.test(labelLow) ||
      /\b(?:transactions?|txns?)\b/i.test(labelLow)) &&
    !/\b(amount|turnover|income|salary)\b/i.test(labelLow)
  ) {
    return false;
  }
  if (fk === "currency") {
    if (/\b(primary|id|identity|document|doc|cnic|snic|nic|passport|license|licence|ntn|tin|address|name)\b/i.test(labelLow)) {
      return false;
    }
    if (pairValue) {
      const pv = pairValue.trim();
      if (!/^(PKR|USD|EUR|GBP|AED|SAR|JPY|CNY|CHF|CAD|AUD|KWD|QAR|BHD|OMR|RS\.?|PAK(?:ISTAN|I)?\s*RUPEES?|RUPEES?|US\s*DOLLARS?|EUROS?|POUNDS?|RIYALS?|DIRHAMS?|LOCAL|FOREIGN)(?:\s*[-/]\s*.+)?$/i.test(pv)) {
        return false;
      }
    }
  }
  if (fk === "source_of_income" && /\bfunds?\s+from\b/i.test(labelLow)) {
    return false;
  }
  if (
    /(employer|business|company|firm|enterprise|shop).*name|name.*(employer|business|company|firm|enterprise|shop)/i.test(fk) &&
    !/(employer|business|company|firm|enterprise|organization|organisation|shop|office|work|proprietor|کاروبار|ادارہ)/i.test(labelClean)
  ) {
    return false;
  }
  if (fk === "employer_name" && /\b(address|adress|addr|nature|occupation|type)\b/i.test(labelClean)) {
    return false;
  }

  // Hard Title of Account vs Opening Date / Account Number / Job Title / Customer Name separation
  const isTitleLbl =
    !/\bjob\s*title\b/i.test(labelClean) &&
    /\b(title\s+of\s+(the\s+)?account|account\s+title|a\/?c\s+title|act\s+title|عنوان\s*کھاتہ|اکاؤنٹ\s*ٹائٹل)\b|^title$/i.test(labelClean);
  const isOpeningDateLbl =
    /\b(account\s+opening\s+date|opening\s+date|date\s+of\s+(account\s+)?opening|a\/?c\s+opening(\s+date)?|acct\s+opening(\s+date)?|date\s+op)\b/i.test(labelClean) ||
    (/\b(account\s+)?opening\b/i.test(labelClean) && /\bdate\b/i.test(labelClean));
  const isBareDateLbl = /^(date|dated|print\s*date|form\s*date|application\s*date|تاریخ)$/i.test(labelClean);

  if (fk === "title_of_account") {
    if (/^(name|customer\s*name|applicant\s*name|full\s*name)$/i.test(labelClean)) return false;
    if (isOpeningDateLbl || isBareDateLbl) return false;
    if (/\b(opening|opened|date|dated|birth|dob|issue|expiry|exp|valid|branch|code|job\s*title|cif|cnic|iban|account\s*(no|num|number|#))\b/i.test(labelClean)) {
      return false;
    }
    if (pairValue && (parseFlexibleDate(pairValue) !== null || /^\d{5}-\d{7}-\d$/.test(pairValue.trim()))) {
      return false;
    }
  }
  if (fk === "opening_date") {
    if (isTitleLbl) return false;
    if (/\b(title|name|holder|applicant|customer|branch|officer|manager|account\s*(no|num|number|#)|cif|cnic|iban|type|purpose|currency|status|mode|mandate|birth|dob|issue|expiry|exp|valid|doi|doe|print|joining|incorporation|maturity)\b/i.test(labelClean)) {
      return false;
    }
    // Allow bare "Date" ONLY inside HEADER section (never mid-form or near signatures)
    if (isBareDateLbl) {
      if (!/^HEADER$/i.test(pairSection || "") || /^print\s*date$/i.test(labelClean)) return false;
    } else if (!isOpeningDateLbl) {
      return false;
    }
    if (pairValue && parseFlexibleDate(pairValue) === null) {
      return false;
    }
  }

  // Strict Account Number vs IBAN / Date / CNIC / Title / Opening separation
  if (fk === "account_number") {
    if (/\b(opening|opened|date|dated|status|category|level|mode|mandate|instruction|operating|type|title|officer|branch|iban|swift|bic|ntn|tin|cif|cnic)\b/i.test(labelClean) && !/\b(account|acct|acc|a\/?c)\s*(no|num|number|#)\b/i.test(labelClean)) {
      return false;
    }
    if (pairValue) {
      const pv = pairValue.trim();
      if (/^[A-Z]{2}\d{2}[A-Z0-9]{11,30}$/i.test(pv.replace(/\s+/g, ""))) return false;
      if (parseFlexibleDate(pv) !== null) return false;
      if (/^\d{5}-\d{7}-\d$/.test(pv)) return false;
    }
  }

  // Strict Branch Code vs Branch Name vs Branch Address separation
  const isFormTitleBanner = /\b(account\s+opening\s+form|customer\s+information\s+form|opening\s+application|asaan\s+account\s+opening)\b/i.test(labelClean);
  const isBareBranchLbl = /^(?:opening\s+)?(?:branch|br\.?)(?:\s*(?:\/|\-)?\s*برانچ)?(?:\s*(?:code\s*(?:&|and|\/)\s*name|name\s*(?:&|and|\/)\s*code|details?))?$/i.test(labelClean);
  if (fk === "branch_code") {
    if (isFormTitleBanner || /\b(address|adress|addr|title|officer|manager|date|iban|swift)\b/i.test(labelClean)) return false;
    if (/\bname\b/i.test(labelClean) && !/\b(code|cd|no\.?|number|#)\b/i.test(labelClean)) return false;
    if (isBareBranchLbl && pairValue && !splitBranchCodeAndName(pairValue).code) return false;
    if (pairValue && !/\d/.test(pairValue)) return false;
  }
  if (fk === "branch_name") {
    if (isFormTitleBanner || /\b(address|adress|addr|officer|manager|date|iban|swift|form)\b/i.test(labelClean)) return false;
    if (/\b(code|cd|no\.?|number|#)\b/i.test(labelClean) && !/\bname\b/i.test(labelClean)) return false;
    if (isBareBranchLbl && pairValue && !splitBranchCodeAndName(pairValue).name) return false;
  }
  if (fk === "branch") {
    if (isFormTitleBanner || /\b(address|adress|addr|officer|manager|date|iban|swift|phone|contact|email|code|cd|form)\b/i.test(labelClean)) return false;
    if (/\b(branch|br\.?)\s*name\b/i.test(labelClean)) return false;
  }

  // Strict Gender guard: only explicit gender values (NEVER guess)
  if (fk === "gender" && pairValue && !/^(male|female|m|f|transgender|other|مرد|عورت)$/i.test(pairValue.trim())) {
    return false;
  }

  // Never pull Next of Kin / Employer / Address / Dates / Family names from Signature Card summary page
  if (
    isSigCard &&
    !SHARED_SS_CARD_EXCLUSIVE_KEYS.has(fk) &&
    /(next_of_kin|employer|business_address|father|mother|city|address|issue|expiry|birth|dob|occupation|salary|income|religion|marital|nationality)/.test(fk)
  ) {
    return false;
  }

  // Never let bare "Date" / "Dated" / "Print Date" match CNIC Issue or Expiry Date
  if (
    isBareDateLbl &&
    /(issue|expiry|birth|dob)/.test(fk)
  ) {
    return false;
  }

  // Strict CNIC Issue / Expiry / Validity vs Name, CNIC Number, and DOB separation
  const isIssueLbl = /\b(issue|issued|issuance|doi|d\.o\.i\.?|اجراء)\b/i.test(labelClean) && !/\b(expir|exp|valid|doe|d\.o\.e)\b/i.test(labelClean);
  const isExpiryLbl = /\b(expir\w*|exp|valid\s*(?:till|upto|until)|validity|doe|d\.o\.e\.?|تنسیخ|میعاد)\b/i.test(labelClean) && !/\b(issue|issued|issuance|doi|d\.o\.i)\b/i.test(labelClean);
  const isDobLbl = /\b(date\s+of\s+birth|d\.?\s*o\.?\s*b\.?|birth\s*date|birthday|پیدائش)\b/i.test(labelClean) && !/\bplace\b/i.test(labelClean);
  if ((isIssueLbl || isExpiryLbl) && (fk === "name_as_per_cnic" || fk === "title_of_account" || fk === "full_name" || fk === "identity_no" || fk === "next_of_kin_cnic" || fk === "date_of_birth")) {
    return false;
  }
  if (isIssueLbl && fk === "cnic_expiry_date") return false;
  if (isExpiryLbl && fk === "cnic_issue_date") return false;
  if (isDobLbl && (fk === "cnic_issue_date" || fk === "cnic_expiry_date" || fk === "opening_date" || fk === "place_of_birth")) {
    return false;
  }
  if ((fk === "cnic_issue_date" || fk === "cnic_expiry_date") && pairValue && /^\d{5}-\d{7}-\d$/.test(pairValue.trim())) {
    return false;
  }

  // Strict Address-kind separation: Present vs Permanent vs Business/Office/Employer/Workplace/Branch
  const isWorkAddrLbl =
    /\b(business|bus\.?|company|firm|shop|store|office|employer|work|workplace|factory|commercial|branch|bank)\b/i.test(labelClean) &&
    /\b(address|adress|addr|پتہ)\b/i.test(labelClean);
  const isBranchAddrLbl = /\b(branch|bank)\b/i.test(labelClean) && /\b(address|adress|addr|پتہ)\b/i.test(labelClean);
  const isPermAddrLbl = /\b(permanent|perm\.?|native|مستقل)\b/i.test(labelClean);
  const isPresentAddrLbl = /\b(present|residential|res\.?|current|mailing|correspondence|موجودہ)\b/i.test(labelClean);
  const fkIsWorkAddr = /(business|bus|company|firm|shop|store|office|employer|work|workplace|factory|commercial).*address/i.test(fk);

  const isEmailLbl = /\b(email|e-mail|web|url)\b/i.test(labelClean);
  if (
    (fk === "present_address" || fk === "present_address_1" || fk === "present_address_2") &&
    (!/\b(address|adress|addr|پتہ)\b/i.test(labelClean) || isEmailLbl)
  ) {
    return false;
  }
  if (
    isWorkAddrLbl &&
    (fk === "present_address" ||
      fk === "present_address_1" ||
      fk === "present_address_2" ||
      fk === "permanent_address" ||
      fk === "present_city" ||
      fk === "permanent_city" ||
      fk === "email_address" ||
      fk === "branch" ||
      fk === "branch_code" ||
      fk === "branch_name" ||
      fk === "name_as_per_cnic" ||
      fk === "title_of_account" ||
      fk === "employer_name" ||
      fk === "business_name" ||
      fk === "name_of_business")
  ) {
    return false;
  }
  if (fkIsWorkAddr && (!isWorkAddrLbl || isBranchAddrLbl)) {
    return false;
  }
  if (
    (fk === "present_address" || fk === "present_address_1" || fk === "present_address_2") &&
    isPermAddrLbl &&
    !isPresentAddrLbl
  ) {
    return false;
  }
  if (fk === "permanent_address" && isPresentAddrLbl && !isPermAddrLbl) {
    return false;
  }

  // Never keep occupation words (e.g. "LABOUR", "SERVICES") as an address value
  if (
    (fk.includes("address") || /\b(address|adress|addr)\b/.test(ruleDescriptor)) &&
    pairValue &&
    BARE_OCCUPATION_RE.test(pairValue.trim())
  ) {
    return false;
  }

  // Never extract bank complaint/helpdesk/support emails as the customer's email address
  if (
    (fk === "email_address" || fk.endsWith("_email")) &&
    pairValue &&
    SHARED_BANK_SUPPORT_EMAIL_RE.test(pairValue)
  ) {
    return false;
  }

  return true;
}

