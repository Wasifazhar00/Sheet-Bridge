import type { ExtractedFieldValue, FieldValidationIssue, SheetTemplate } from "../types";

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

function parseFlexibleDate(raw: string): Date | null {
  const s = raw.trim();
  if (!s) return null;

  // YYYY-MM-DD
  let m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (m) {
    const y = Number(m[1]);
    const mo = Number(m[2]);
    const d = Number(m[3]);
    const dt = new Date(y, mo - 1, d);
    if (dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d) return dt;
    return null;
  }

  // DD-MM-YYYY
  m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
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

/**
 * Offline banking document validator: detects missing required fields, invalid CNIC/IBAN/mobile/email,
 * low-confidence OCR/extraction results, and cross-field conflicts (e.g. IBAN vs Account Number,
 * CNIC Expiry before Issue Date, DOB under 18 or in future).
 */
export function validateExtractedFields(
  fields: ExtractedFieldValue[],
  template: SheetTemplate,
  hasTextLayer = true
): FieldValidationIssue[] {
  const issues: FieldValidationIssue[] = [];
  const byKey = new Map<string, ExtractedFieldValue>();
  for (const f of fields) byKey.set(f.key, f);

  if (!hasTextLayer) {
    issues.push({
      fieldKey: "_document",
      fieldLabel: "Document",
      severity: "error",
      message: "Scanned image PDF has no text layer. Verify fields manually from page view.",
    });
  }

  const ruleMap = new Map(template.fields.map((r) => [r.key, r]));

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
          message: cleaned.startsWith("PK") && cleaned.length !== 24
            ? `PK IBAN must be 24 characters (found ${cleaned.length}).`
            : "IBAN failed ISO 13616 MOD-97 checksum.",
        });
      }
    }

    // Mobile / Phone check
    if (f.key === "mobile_no" || f.key === "next_of_kin_contact") {
      const digits = val.replace(/\D/g, "");
      if (digits.length < 10 || digits.length > 13) {
        issues.push({
          fieldKey: f.key,
          fieldLabel: f.label,
          severity: "warning",
          message: `Phone number length looks unusual (${digits.length} digits).`,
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

    // Date validation
    if (f.type === "date") {
      const parsed = parseFlexibleDate(val);
      if (!parsed) {
        issues.push({
          fieldKey: f.key,
          fieldLabel: f.label,
          severity: "warning",
          message: "Date format could not be verified.",
        });
      } else if (f.key === "date_of_birth") {
        const now = new Date();
        if (parsed > now) {
          issues.push({
            fieldKey: f.key,
            fieldLabel: f.label,
            severity: "error",
            message: "Date of Birth cannot be in the future.",
          });
        } else {
          const age = now.getFullYear() - parsed.getFullYear();
          if (age < 18) {
            issues.push({
              fieldKey: f.key,
              fieldLabel: f.label,
              severity: "warning",
              message: "Applicant appears under 18 (verify minor account).",
            });
          }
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
  const expiryDt = parseFlexibleDate(byKey.get("cnic_expiry_date")?.value ?? "");
  if (issueDt && expiryDt && expiryDt <= issueDt) {
    issues.push({
      fieldKey: "cnic_expiry_date",
      fieldLabel: byKey.get("cnic_expiry_date")?.label || "CNIC Expiry Date",
      severity: "error",
      message: "CNIC Expiry Date must be after Issue Date.",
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
 * Normalizes a single banking field value deterministically offline:
 * - CNIC / SNIC: XXXXX-XXXXXXX-X
 * - IBAN: uppercase, spaceless
 * - Mobile / Phone: Pakistani +92 / 0092 normalized to 03XXXXXXXXX
 * - Names / Titles: collapsed spaces & uppercase
 * - All others: trimmed & collapsed internal whitespace (preserving Urdu)
 */
export function normalizeBankingFieldValue(fieldKey: string, raw: string): string {
  const trimmed = raw.replace(/\s+/g, " ").trim();
  if (!trimmed) return "";

  if (fieldKey === "identity_no" || fieldKey === "next_of_kin_cnic") {
    const digits = trimmed.replace(/\D/g, "");
    if (digits.length === 13) {
      return `${digits.slice(0, 5)}-${digits.slice(5, 12)}-${digits.slice(12)}`;
    }
    return trimmed;
  }

  if (fieldKey === "iban") {
    return trimmed.replace(/\s+/g, "").toUpperCase();
  }

  if (fieldKey === "account_number") {
    const noSpaces = trimmed.replace(/\s+/g, "");
    return /^[\d-]+$/.test(noSpaces) ? noSpaces.replace(/-/g, "") : trimmed;
  }

  if (fieldKey === "mobile_no" || fieldKey === "next_of_kin_contact") {
    let digits = trimmed.replace(/\D/g, "");
    if (digits.startsWith("0092") && digits.length === 14) {
      digits = `0${digits.slice(4)}`;
    } else if (digits.startsWith("92") && digits.length === 12) {
      digits = `0${digits.slice(2)}`;
    }
    return digits.length >= 10 && digits.length <= 11 ? digits : trimmed;
  }

  if (fieldKey === "gender") {
    const lower = trimmed.toLowerCase();
    if (lower === "m" || lower === "male") return "MALE";
    if (lower === "f" || lower === "female") return "FEMALE";
    return trimmed;
  }

  if (
    fieldKey === "title_of_account" ||
    fieldKey === "name_as_per_cnic" ||
    fieldKey === "father_husband_name" ||
    fieldKey === "mother_name" ||
    fieldKey === "next_of_kin_name"
  ) {
    // Only uppercase pure-ASCII Latin names so Urdu text stays untouched
    if (/^[\x00-\x7F]+$/.test(trimmed)) {
      return trimmed.toUpperCase();
    }
    return trimmed;
  }

  return trimmed;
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

