import type { AccountPacketType } from "./accountPacketRules";
import { parseFlexibleDate } from "./validation";

export type ComparisonMode = "exact" | "logical";
export type ValueDiffStatus = "match" | "new" | "replaces" | "pdf_blank";

export interface ValueComparisonResult {
  status: ValueDiffStatus;
  mode: ComparisonMode;
  isEquivalent: boolean;
  reason: string;
}

const EXACT_FIELD_KEYS = new Set<string>([
  "cif_no",
  "account_number",
  "iban",
  "identity_no",
  "cnic_issue_date",
  "cnic_expiry_date",
  "date_of_birth",
  "opening_date",
  "next_of_kin_cnic",
  "funds_provider_cnic",
  "remitter_cnic",
  "employee_no",
  "public_servant_bs_grade",
  "branch_code",
  "email_address",
]);

function normalizeSpacing(raw: string): string {
  return (raw || "").replace(/[\s\u00A0]+/g, " ").trim();
}

export function getValueComparisonMode(fieldKey: string, label = ""): ComparisonMode {
  const fk = (fieldKey || "").toLowerCase();
  const lbl = normalizeSpacing(label).toLowerCase();
  if (EXACT_FIELD_KEYS.has(fk)) return "exact";
  if (
    /\b(cif|iban|cnic|snic|nic\s*no|account\s*number|acct\s*no|a\/?c\s*no|expiry|exp\.?\s*date|issue\s*date|d\.?o\.?i|d\.?o\.?e|d\.?o\.?b|date\s*of\s*birth|employee\s*no|cmc|bs\s*grade|bps|branch\s*code|email)\b/.test(
      `${fk} ${lbl}`
    )
  ) {
    return "exact";
  }
  return "logical";
}

function isDateLikeField(fieldKey: string, label = ""): boolean {
  const tag = `${fieldKey} ${label}`.toLowerCase();
  return /\b(date|dob|issue|expiry|exp\.?\s*date|opening|valid|d\.?o\.?i|d\.?o\.?e|d\.?o\.?b)\b/.test(tag) &&
    !/\b(mandate|update)\b/.test(tag);
}

function isCnicField(fieldKey: string, label = ""): boolean {
  const tag = `${fieldKey} ${label}`.toLowerCase();
  return (
    fieldKey === "identity_no" ||
    fieldKey.endsWith("_cnic") ||
    /\b(cnic|snic|nic\s*no)\b/.test(tag)
  ) && !isDateLikeField(fieldKey, label);
}

function canonicalDateKey(raw: string): string | null {
  const parsed = parseFlexibleDate(raw);
  if (!parsed) return null;
  const y = parsed.getFullYear();
  const m = String(parsed.getMonth() + 1).padStart(2, "0");
  const d = String(parsed.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

function canonicalAccountType(raw: string): string {
  return normalizeSpacing(raw)
    .toLowerCase()
    .replace(/^\d{2,5}\s*[—–\-/:|]+\s*(?=[a-z])/, "")
    .replace(/[-_/.,]+/g, " ")
    .replace(/\b(assan|asan)\b/g, "asaan")
    .replace(/\bsavings\b/g, "saving")
    .replace(/\b(a\/?c|acct|ac)\b/g, "account")
    .replace(/\bcurr\b/g, "current")
    .replace(/\s+/g, " ")
    .trim();
}

function canonicalMandate(raw: string): string {
  const v = normalizeSpacing(raw).toLowerCase().replace(/[-_./]+/g, " ");
  if (/\b(individual|single|singly|self|sole|one\s*signer|single\s*authority)\b/.test(v)) {
    return "single";
  }
  if (/\b(either\s*(?:or)?\s*survivor|e\s*\/?\s*s|eos)\b/.test(v)) {
    return "either_or_survivor";
  }
  if (/\b(joint|jointly|both)\b/.test(v)) {
    return "joint";
  }
  return v;
}

function canonicalTitleSalutation(raw: string): string {
  const v = normalizeSpacing(raw).toLowerCase().replace(/[.\s]+/g, "");
  if (v === "mr" || v === "mister" || v === "janab") return "mr";
  if (v === "mrs" || v === "missus") return "mrs";
  if (v === "ms" || v === "miss") return "ms";
  if (v === "dr" || v === "doctor") return "dr";
  return normalizeSpacing(raw).toLowerCase();
}

function canonicalGender(raw: string): string {
  const v = normalizeSpacing(raw).toLowerCase();
  if (v === "m" || v === "male" || v === "مرد") return "male";
  if (v === "f" || v === "female" || v === "عورت") return "female";
  return v;
}

function canonicalMaritalStatus(raw: string): string {
  const v = normalizeSpacing(raw).toLowerCase().replace(/[-_.\s]+/g, " ");
  if (v === "s" || v === "single" || v === "unmarried" || v === "un married" || v === "bachelor") {
    return "single";
  }
  if (v === "m" || v === "married") return "married";
  if (v === "w" || v === "widow" || v === "widowed") return "widowed";
  if (v === "d" || v === "divorced") return "divorced";
  return v;
}

function canonicalResidenceStatus(raw: string): string {
  const v = normalizeSpacing(raw).toLowerCase().replace(/[-_.\s]+/g, " ");
  if (/\bnon\s*resident\b|\bnri\b|\boverseas\b/.test(v)) return "non_resident";
  if (/\bresident\b/.test(v)) return "resident";
  return v;
}

function canonicalCountryOrNationality(raw: string, isNationality: boolean): string {
  const v = normalizeSpacing(raw).toLowerCase().replace(/[.\-_]+/g, " ").replace(/\s+/g, " ").trim();
  if (/^(pk|pak|pakistan|pakistani|islamic republic of pakistan)$/.test(v)) {
    return isNationality ? "pakistani" : "pakistan";
  }
  if (/^(ksa|saudi|saudia|saudi arabia|kingdom of saudi arabia)$/.test(v)) return "saudi_arabia";
  if (/^(uae|u a e|united arab emirates|dubai|abu dhabi)$/.test(v)) return "uae";
  if (/^(uk|u k|united kingdom|britain|great britain|england)$/.test(v)) return "uk";
  if (/^(us|u s|usa|u s a|united states|united states of america|america)$/.test(v)) return "usa";
  return v;
}

function canonicalBooleanPref(raw: string): string | null {
  const v = normalizeSpacing(raw).toLowerCase().replace(/[-_./]+/g, " ");
  if (/^(yes|y|true|1|required|req|exempt|exempted|applicable|agree|agreed|checked)$/.test(v)) {
    return "yes";
  }
  if (
    /^(no|n|false|0|not required|non exempt|not exempt|not applicable|n a|na|none|nil|no need)$/.test(v)
  ) {
    return "no";
  }
  if (/\bnot\s+a?\s*us\s*person\b|\bnon[\s-]*us\s*person\b/.test(v)) {
    return "non_us_person";
  }
  return null;
}

function canonicalPhone(raw: string): string | null {
  const digits = (raw || "").replace(/\D/g, "");
  if (digits.length < 7) return null;
  if (digits.startsWith("0092") && digits.length >= 13) return `0${digits.slice(4)}`;
  if (digits.startsWith("92") && digits.length === 12) return `0${digits.slice(2)}`;
  if (!digits.startsWith("0") && digits.length === 10 && digits.startsWith("3")) {
    return `0${digits}`;
  }
  return digits;
}

function canonicalMoney(raw: string): number | null {
  const cleaned = normalizeSpacing(raw)
    .replace(/\b(pkr|rs\.?|rupees?)\b/gi, "")
    .replace(/\/-|,/g, "")
    .trim();
  if (!cleaned || !/^-?\d+(?:\.\d+)?$/.test(cleaned)) return null;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : null;
}

function canonicalRelation(raw: string): string {
  const v = normalizeSpacing(raw).toLowerCase().replace(/[.\s]+/g, " ").trim();
  if (/^(s\s*\/\s*o|son|beta)$/.test(v)) return "son";
  if (/^(d\s*\/\s*o|daughter|beti)$/.test(v)) return "daughter";
  if (/^(w\s*\/\s*o|wife|spouse|biwi)$/.test(v)) return "wife";
  if (/^(h\s*\/\s*o|husband|shohar)$/.test(v)) return "husband";
  if (/^(f\s*\/\s*o|father|walid)$/.test(v)) return "father";
  if (/^(mother|walida|m\s*\/\s*o)$/.test(v)) return "mother";
  if (/^(brother|bhai)$/.test(v)) return "brother";
  if (/^(sister|behn)$/.test(v)) return "sister";
  return v;
}

function canonicalOccupationOrSource(raw: string): string {
  const v = normalizeSpacing(raw).toLowerCase().replace(/[-_/.,]+/g, " ").replace(/\s+/g, " ").trim();
  if (/^(salary|salaried|salaried person|salaried individual|monthly salary)$/.test(v)) {
    return "salaried";
  }
  if (/^(service|services|private service|private job)$/.test(v)) return "services";
  if (/^(labour|labor|labourer|laborer|daily wager|mazdoor)$/.test(v)) return "labour";
  if (/^(agriculture|agriculturist|farmer|farming|zamindar)$/.test(v)) return "agriculture";
  if (/^(housewife|house wife|house hold|household|home maker|homemaker)$/.test(v)) {
    return "housewife";
  }
  if (/^(govt|government|govt employee|government employee|government servant|public servant|civil servant)$/.test(v)) {
    return "govt_employee";
  }
  if (/^(retired|pension|pensioner)$/.test(v)) return "retired";
  if (/^(student|study)$/.test(v)) return "student";
  if (/^(unemployed|no income|dependent)$/.test(v)) return "unemployed";
  if (/^(business|businessman|business person|business owner|proprietor|sole proprietor)$/.test(v)) {
    return "business";
  }
  if (/^(self employed|self employment)$/.test(v)) return "self_employed";
  return v;
}

function canonicalAddress(raw: string): { tokens: string; compact: string } {
  const expanded = normalizeSpacing(raw)
    .toLowerCase()
    .replace(/['’"`.,:;()\/\-–—#]+/g, " ")
    .replace(/\bp\.?\s*o\.?\b/g, "post office")
    .replace(/\bteh\.?\b/g, "tehsil")
    .replace(/\bdistt?\.?\b/g, "district")
    .replace(/\bvill\.?\b/g, "village")
    .replace(/\bmoh\.?\b/g, "mohallah")
    .replace(/\bst\.?\b/g, "street")
    .replace(/\brd\.?\b/g, "road")
    .replace(/\bh\.?\s*no\.?\b/g, "house no")
    .replace(/\s+/g, " ")
    .trim();
  return {
    tokens: expanded,
    compact: expanded.replace(/\s+/g, ""),
  };
}

function canonicalNameOrText(raw: string): string {
  return normalizeSpacing(raw)
    .toLowerCase()
    .replace(/['’"`.,:;()\-–—]+/g, " ")
    .replace(/\b(mohammad|muhammad|mohammed|muhammed|mohd|md)\b/g, "muhammad")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Compares an Excel Data sheet cell value with an extracted PDF value.
 * Strict word-for-word/exact comparison is used for critical identifiers & dates (CIF, Account No, CNIC, Expiry Date, etc.),
 * while context-based logical equivalence is used for descriptive/categorical fields (Account Type, Mandate, Country, Phones, Addresses, Income, etc.).
 */
export function compareExcelAndPdfValues(
  fieldKey: string,
  excelLabel: string,
  excelValue: string,
  pdfValue: string
): ValueComparisonResult {
  const excelTrim = normalizeSpacing(excelValue);
  const pdfTrim = normalizeSpacing(pdfValue);
  const mode = getValueComparisonMode(fieldKey, excelLabel);

  if (!pdfTrim) {
    return {
      status: "pdf_blank",
      mode,
      isEquivalent: false,
      reason: "Blank or not present in PDF",
    };
  }

  if (!excelTrim) {
    return {
      status: "new",
      mode,
      isEquivalent: false,
      reason: "Excel cell is blank — new value from PDF",
    };
  }

  if (excelTrim.toLowerCase() === pdfTrim.toLowerCase()) {
    return {
      status: "match",
      mode,
      isEquivalent: true,
      reason: mode === "exact" ? "Exact word-for-word match" : "Matches Excel value",
    };
  }

  if (mode === "exact") {
    if (isDateLikeField(fieldKey, excelLabel)) {
      const d1 = canonicalDateKey(excelTrim);
      const d2 = canonicalDateKey(pdfTrim);
      if (d1 && d2 && d1 === d2) {
        return {
          status: "match",
          mode: "exact",
          isEquivalent: true,
          reason: `Same exact date (${d1})`,
        };
      }
      return {
        status: "replaces",
        mode: "exact",
        isEquivalent: false,
        reason: "Exact date differs",
      };
    }

    if (isCnicField(fieldKey, excelLabel)) {
      const d1 = excelTrim.replace(/\D/g, "");
      const d2 = pdfTrim.replace(/\D/g, "");
      if (d1.length === 13 && d1 === d2 && excelTrim === pdfTrim) {
        return {
          status: "match",
          mode: "exact",
          isEquivalent: true,
          reason: "Exact CNIC match",
        };
      }
      return {
        status: "replaces",
        mode: "exact",
        isEquivalent: false,
        reason: d1 === d2 ? "Exact CNIC dash formatting differs" : "Exact CNIC number differs",
      };
    }

    return {
      status: "replaces",
      mode: "exact",
      isEquivalent: false,
      reason: "Word-for-word identifier differs",
    };
  }

  // Context-based logical comparison
  const fk = (fieldKey || "").toLowerCase();
  const lbl = normalizeSpacing(excelLabel).toLowerCase();

  if (fk === "account_type" || /\b(account\s*type|product\s*choosen|product\s*chosen|scheme)\b/.test(lbl)) {
    if (canonicalAccountType(excelTrim) === canonicalAccountType(pdfTrim)) {
      return {
        status: "match",
        mode: "logical",
        isEquivalent: true,
        reason: "Logical match (same Account Type / Product)",
      };
    }
    return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Account Type differs" };
  }

  if (
    fk === "mandate_of_account" ||
    fk === "operating_instructions" ||
    fk === "mode_of_operation" ||
    /\b(mandate|operating\s*instructions|mode\s*of\s*operation)\b/.test(lbl)
  ) {
    if (canonicalMandate(excelTrim) === canonicalMandate(pdfTrim)) {
      return {
        status: "match",
        mode: "logical",
        isEquivalent: true,
        reason: `Logical match (${excelTrim} ≈ ${pdfTrim})`,
      };
    }
    return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Mandate differs" };
  }

  if (/^title$/i.test(lbl) && fk !== "title_of_account") {
    if (canonicalTitleSalutation(excelTrim) === canonicalTitleSalutation(pdfTrim)) {
      return {
        status: "match",
        mode: "logical",
        isEquivalent: true,
        reason: "Logical match (same salutation)",
      };
    }
    return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Title differs" };
  }

  if (fk === "gender" || /\bgender|sex\b/.test(lbl)) {
    if (canonicalGender(excelTrim) === canonicalGender(pdfTrim)) {
      return { status: "match", mode: "logical", isEquivalent: true, reason: "Logical match (same gender)" };
    }
    return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Gender differs" };
  }

  if (fk === "marital_status" || /\bmarital\b/.test(lbl)) {
    if (canonicalMaritalStatus(excelTrim) === canonicalMaritalStatus(pdfTrim)) {
      return { status: "match", mode: "logical", isEquivalent: true, reason: "Logical match (same marital status)" };
    }
    return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Marital status differs" };
  }

  if (fk === "residence_status" || /\bresidence\s*status\b/.test(lbl)) {
    if (canonicalResidenceStatus(excelTrim) === canonicalResidenceStatus(pdfTrim)) {
      return { status: "match", mode: "logical", isEquivalent: true, reason: "Logical match (same residence status)" };
    }
    return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Residence status differs" };
  }

  if (
    fk === "nationality" ||
    fk === "country_of_birth" ||
    fk === "country_of_residence" ||
    fk === "remitter_country" ||
    /\b(nationality|citizenship|country)\b/.test(lbl)
  ) {
    const isNat = fk === "nationality" || /\bnationality|citizenship\b/.test(lbl);
    if (canonicalCountryOrNationality(excelTrim, isNat) === canonicalCountryOrNationality(pdfTrim, isNat)) {
      return { status: "match", mode: "logical", isEquivalent: true, reason: "Logical match (same country/nationality)" };
    }
    return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Country/Nationality differs" };
  }

  if (fk === "currency" || /\bcurrency\b/.test(lbl)) {
    const c1 = normalizeSpacing(excelTrim).toLowerCase().replace(/^(rs\.?|rupees?|pak\s*rupees?)$/, "pkr");
    const c2 = normalizeSpacing(pdfTrim).toLowerCase().replace(/^(rs\.?|rupees?|pak\s*rupees?)$/, "pkr");
    if (c1 === c2) {
      return { status: "match", mode: "logical", isEquivalent: true, reason: "Logical match (same currency)" };
    }
    return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Currency differs" };
  }

  const bool1 = canonicalBooleanPref(excelTrim);
  const bool2 = canonicalBooleanPref(pdfTrim);
  if (bool1 && bool2) {
    if (bool1 === bool2) {
      return { status: "match", mode: "logical", isEquivalent: true, reason: `Logical match (${excelTrim} ≈ ${pdfTrim})` };
    }
    return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Option differs" };
  }

  if (
    fk === "mobile_no" ||
    fk === "alternate_mobile_no" ||
    fk === "residence_phone" ||
    fk === "office_phone" ||
    fk === "next_of_kin_contact" ||
    fk === "funds_provider_mobile" ||
    fk === "remitter_contact" ||
    /\b(mobile|phone|cell|contact|tel|ptcl)\b/.test(lbl)
  ) {
    const p1 = canonicalPhone(excelTrim);
    const p2 = canonicalPhone(pdfTrim);
    if (p1 && p2) {
      if (p1 === p2) {
        return { status: "match", mode: "logical", isEquivalent: true, reason: "Logical match (same phone digits)" };
      }
      return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Phone number differs" };
    }
  }

  if (
    fk === "monthly_income" ||
    /\b(income|salary|turnover|amount|limit|balance)\b/.test(`${fk} ${lbl}`)
  ) {
    const m1 = canonicalMoney(excelTrim);
    const m2 = canonicalMoney(pdfTrim);
    if (m1 !== null && m2 !== null) {
      if (m1 === m2) {
        return { status: "match", mode: "logical", isEquivalent: true, reason: "Logical match (same amount)" };
      }
      return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Amount differs" };
    }
  }

  if (fk.includes("relation") || /\b(relation|relationship|rishta)\b/.test(lbl)) {
    if (canonicalRelation(excelTrim) === canonicalRelation(pdfTrim)) {
      return { status: "match", mode: "logical", isEquivalent: true, reason: "Logical match (same relationship)" };
    }
    return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Relationship differs" };
  }

  if (
    fk === "occupation" ||
    fk === "source_of_income" ||
    fk === "source_of_funds" ||
    /\b(occupation|profession|nature\s+of.*business|source\s+of\s+(?:income|funds?))\b/.test(lbl)
  ) {
    if (canonicalOccupationOrSource(excelTrim) === canonicalOccupationOrSource(pdfTrim)) {
      return { status: "match", mode: "logical", isEquivalent: true, reason: `Logical match (${excelTrim} ≈ ${pdfTrim})` };
    }
    return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Occupation / source differs" };
  }

  if (
    fk.includes("address") ||
    fk.includes("city") ||
    fk === "place_of_birth" ||
    /\b(address|adress|addr|city|place\s+of\s+birth|tehsil|district)\b/.test(lbl)
  ) {
    const a1 = canonicalAddress(excelTrim);
    const a2 = canonicalAddress(pdfTrim);
    if (a1.tokens === a2.tokens || (a1.compact.length >= 4 && a1.compact === a2.compact)) {
      return {
        status: "match",
        mode: "logical",
        isEquivalent: true,
        reason: "Logical match (same location / wording)",
      };
    }
    return { status: "replaces", mode: "logical", isEquivalent: false, reason: "Address / place differs" };
  }

  if (fk === "branch" || fk === "branch_name") {
    const stripBranchCode = (s: string) =>
      normalizeSpacing(s)
        .toLowerCase()
        .replace(/\(\s*\d{2,6}\s*\)/g, " ")
        .replace(/^\d{2,6}\s*[-–—:|\/]+\s*/, "")
        .replace(/\s+/g, " ")
        .trim();
    if (stripBranchCode(excelTrim) && stripBranchCode(excelTrim) === stripBranchCode(pdfTrim)) {
      return { status: "match", mode: "logical", isEquivalent: true, reason: "Logical match (same branch)" };
    }
  }

  // General logical text match (punctuation / spacing / Mohammad vs Muhammad variants)
  if (canonicalNameOrText(excelTrim) === canonicalNameOrText(pdfTrim)) {
    return {
      status: "match",
      mode: "logical",
      isEquivalent: true,
      reason: "Logical match (formatting/spacing equivalent)",
    };
  }

  return {
    status: "replaces",
    mode: "logical",
    isEquivalent: false,
    reason: "Different value — review/update",
  };
}

/**
 * Determines whether a field on the Excel Data sheet is logically required
 * for the selected Account Packet Type. Irrelevant or optional fields are unchecked
 * by default while still remaining visible and manually checkable.
 */
export function isFieldRequiredForAccountType(
  fieldKey: string,
  excelLabel: string,
  packetType: AccountPacketType | string | undefined,
  context?: {
    hasRemittanceDataInPdf?: boolean;
    hasFundsProviderDataInPdf?: boolean;
    excelValue?: string;
  }
): boolean {
  const fk = (fieldKey || "").toLowerCase();
  const lbl = normalizeSpacing(excelLabel).toLowerCase();
  const combined = `${fk} ${lbl}`;

  // 1. Remittance fields belong strictly to Home Remittance / e-Remittance accounts
  if (/^(remitter_|remittance_)/.test(fk) || /\b(remitter|remittance|e[\s-]*remit)\b/.test(lbl)) {
    return packetType === "remittance" || Boolean(packetType === "remittance" && context?.hasRemittanceDataInPdf);
  }

  // 2. Funds Provider / Dependent source fields belong strictly to Joint / Minor / Dependent accounts
  if (
    /^(funds_provider_|funds_from$)/.test(fk) ||
    /\b(funds?\s*provider|in\s+capacity\s+of|funds?\s+from)\b/.test(lbl)
  ) {
    return packetType === "joint-minor-eos";
  }

  // 3. Public Servant / Govt Employee fields belong to Salaried / Govt accounts
  if (
    fk === "public_servant_bs_grade" ||
    fk === "employee_no" ||
    fk === "department" ||
    fk === "present_department" ||
    /\b(public\s*servant|bs\s*grade|bps|cmc|employee\s*no|parent\s*department|present\s*dept|place\s*of\s*posting)\b/.test(lbl)
  ) {
    return packetType === "salaried";
  }

  // 4. Employer / Business-specific entity fields
  if (
    fk === "employer_name" ||
    fk === "business_address" ||
    fk === "employer_address" ||
    fk === "employer_group" ||
    /\b(name\s+of.*business|business\s*address|employer\s*name|employer\s*address|employer\s*group)\b/.test(lbl)
  ) {
    if (packetType === "asaan" || packetType === "joint-minor-eos" || packetType === "remittance") {
      return false;
    }
    return true;
  }

  // 5. Bank-constant internal cells (Opening Date / Currency / Branch) when already populated in Excel
  // Keep them unchecked unless blank so branch presets aren't accidentally overwritten by form print dates
  if (
    (fk === "opening_date" || fk === "currency") &&
    Boolean(normalizeSpacing(context?.excelValue || ""))
  ) {
    return false;
  }

  // 6. Optional secondary phone ("Contact No. (Other)" / Landline / Office Phone) when not needed
  if (
    (fk === "alternate_mobile_no" || fk === "residence_phone" || fk === "office_phone") &&
    packetType === "asaan"
  ) {
    return Boolean(combined); // Check if PDF actually has a non-empty differing value (caller already checks non-empty & diff)
  }

  return true;
}
