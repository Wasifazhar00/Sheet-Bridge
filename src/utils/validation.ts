import type { ExtractedFieldValue, FieldType, FieldValidationIssue, SheetTemplate } from "../types";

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

/**
 * Validates Pakistani / international IBAN via ISO 13616 MOD-97 checksum.
 */
export function isValidIbanMod97(raw: string): boolean {
  const cleaned = raw.replace(/\s+/g, "").toUpperCase();
  if (!/^[A-Z]{2}\d{2}[A-Z0-9]{11,30}$/.test(cleaned)) return false;
  if (cleaned.startsWith("PK") && cleaned.length !== 24) return false;

  const rearranged = cleaned.slice(4) + cleaned.slice(0, 4);
  let remainder = 0;
  for (let i = 0; i < rearranged.length; i++) {
    const ch = rearranged.charCodeAt(i);
    if (ch >= 48 && ch <= 57) {
      remainder = (remainder * 10 + (ch - 48)) % 97;
    } else if (ch >= 65 && ch <= 90) {
      const val = ch - 55; // A=10 .. Z=35
      remainder = (remainder * 100 + val) % 97;
    } else {
      return false;
    }
  }
  return remainder === 1;
}

function isLifetimeKeyword(raw: string): boolean {
  return /^(life\s*time|lifetime|n\/?a\s*-?\s*lifetime)$/i.test(raw.trim());
}

export function parseFlexibleDate(raw: string): Date | null {
  const s = raw.trim().replace(/\s+/g, " ");
  if (!s) return null;

  // YYYY-MM-DD, YYYY/MM/DD, YYYY.MM.DD
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
  if (m) {
    const y = Number(m[1]);
    const mo = Number(m[2]);
    const d = Number(m[3]);
    const dt = new Date(y, mo - 1, d);
    if (dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d) return dt;
    return null;
  }

  // DD-MM-YYYY, DD/MM/YYYY, DD.MM.YYYY
  m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/);
  if (m) {
    const d = Number(m[1]);
    const mo = Number(m[2]);
    const y = Number(m[3]);
    const dt = new Date(y, mo - 1, d);
    if (dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d) return dt;
    return null;
  }

  return null;
}

function formatDateDMY(dt: Date): string {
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
 * Offline banking document validator: detects missing required fields, invalid CNIC/IBAN/mobile/email,
 * expired or soon-expiring CNICs, exact minor age checks, low-confidence OCR/extraction results,
 * and cross-field conflicts (IBAN vs Account Number, CNIC Expiry vs Issue Date, Account Title vs Customer Name).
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

    // IBAN MOD-97 validation
    if (f.key === "iban") {
      const cleaned = val.replace(/\s+/g, "").toUpperCase();
      if (!isValidIbanMod97(cleaned)) {
        issues.push({
          fieldKey: f.key,
          fieldLabel: f.label,
          severity: "error",
          message:
            cleaned.startsWith("PK") && cleaned.length !== 24
              ? `PK IBAN must be 24 characters (found ${cleaned.length}).`
              : "IBAN failed ISO 13616 MOD-97 checksum.",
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
          message: "Date format could not be verified (use DD-MM-YYYY).",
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

  // Cross-field conflict: Account Number vs IBAN trailing digits
  const accVal = byKey.get("account_number")?.value.replace(/\D/g, "") ?? "";
  const ibanVal = byKey.get("iban")?.value.replace(/\s+/g, "").toUpperCase() ?? "";
  if (accVal.length >= 6 && ibanVal.length === 24 && !ibanVal.endsWith(accVal)) {
    issues.push({
      fieldKey: "account_number",
      fieldLabel: byKey.get("account_number")?.label || "Account Number",
      severity: "error",
      message: "Account Number does not match the end of the extracted IBAN.",
    });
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
  return /(^|_)(present_address|permanent_address|mailing_address|business_address|address)(_|$)/.test(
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
 * - IBAN: uppercase, spaceless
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

  if (fieldKey === "iban") {
    return cleaned.replace(/\s+/g, "").toUpperCase();
  }

  if (fieldKey === "account_number") {
    const noSpaces = cleaned.replace(/\s+/g, "");
    return /^[\d-]+$/.test(noSpaces) ? noSpaces.replace(/-/g, "") : cleaned;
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
 * Returns normalized duplicate-check tokens (Account#, IBAN, CNIC, Invoice#) for a record.
 */
export function getDuplicateSignatures(values: Record<string, string>): string[] {
  const keys = ["account_number", "iban", "identity_no", "invoice_no"];
  const sigs: string[] = [];
  for (const k of keys) {
    const raw = (values[k] ?? "").trim();
    if (!raw) continue;
    const norm =
      k === "iban"
        ? raw.replace(/\s+/g, "").toUpperCase()
        : raw.replace(/[^a-zA-Z0-9]/g, "").toUpperCase();
    if (norm.length >= 5) {
      sigs.push(`${k}:${norm}`);
    }
  }
  return sigs;
}
