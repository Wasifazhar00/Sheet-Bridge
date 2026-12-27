import type {
  AiMiniToolsConfig,
  ApplicantRole,
  CustomSynonymEntry,
  DependentClassification,
  ExtractionResult,
  FormKeyValuePair,
  JointAccountMode,
  LearnedRule,
  ParsedPdfDocument,
  PdfLine,
  SheetTemplate,
} from "../types";
import { extractFieldsFromDocument } from "./extractor";
import { DEFAULT_AI_TOOLS_CONFIG } from "./semanticBrain";
import { normalizeForMatching } from "./urduText";

export interface DetectedApplicantExtraction {
  role: ApplicantRole;
  label: string;
  extraction: ExtractionResult;
  pageNumbers: number[];
  incomeStatus: DependentClassification;
  accountTitle?: string;
  customerName?: string;
}

export interface JointPacketRecordInput {
  id: string;
  label: string;
  sourceFile: string;
  role: ApplicantRole;
  values: Record<string, string>;
  accountTitle?: string;
  customerName?: string;
  incomeStatus?: DependentClassification;
  jointAccountMode?: JointAccountMode;
  fundsProviderName?: string;
  fundsProviderSource?: string;
}

const SHARED_ACCOUNT_KEYS = new Set([
  "title_of_account",
  "account_number",
  "account_type",
  "currency",
  "opening_date",
  "opening_officer",
  "branch_code",
  "branch_name",
  "branch",
  "referral_type",
  "operation_mode",
  "mode_of_transactions",
  "purpose_of_account",
  "cheque_book",
]);

const DEPENDENT_HOUSEWIFE_RE =
  /\b(house\s*-?\s*wife|home\s*-?\s*maker|gharelo|گھریلو|خاتون\s*خانہ)\b/i;
const DEPENDENT_STUDENT_RE =
  /\b(student|scholar|talib\s*-?\s*ilm|طالب\s*علم)\b/i;
const DEPENDENT_MINOR_RE =
  /\b(minor|juvenile|child|nabaligh|under\s*-?\s*18|نابالغ)\b/i;
const DEPENDENT_UNEMPLOYED_RE =
  /\b(unemployed|un\s*-?\s*employed|not\s+working|house\s*-?\s*hold\s*member|household\s*member|dependent|dependents|no\s+income|gair\s*mulazim|بے\s*روزگار|زیر\s*کفالت|گھریلو\s*فرد)\b/i;
const EMPTY_INCOME_RE = /^(none|nil|n\/a|na|-+|0|0\.00|not\s+applicable|no\s+source)$/i;
const RETIRED_RE = /\b(retired|pensioner\s*\(?no\s*income\)?)\b/i;

function pickIncomeFieldsFromValues(values: Record<string, string>): {
  occupation: string;
  sourceOfIncome: string;
  employer: string;
  incomeAmount: string;
  category: string;
} {
  let occupation = values.occupation || values.profession || "";
  let sourceOfIncome = values.source_of_income || values.source_of_funds || "";
  let employer = values.employer_name || values.employer || values.business_name || "";
  let incomeAmount = values.monthly_income || values.annual_income || values.salary || "";
  let category = values.customer_type || values.customer_category || values.employment_status || "";

  for (const [k, rawVal] of Object.entries(values)) {
    const val = (rawVal || "").trim();
    if (!val) continue;
    const lk = k.toLowerCase();
    if (!occupation && /(occupation|profession|job_title|designation)/.test(lk)) {
      occupation = val;
    } else if (!sourceOfIncome && /(source_of_income|source_of_fund|income_source|fund_source|funds_source)/.test(lk)) {
      sourceOfIncome = val;
    } else if (!employer && /(employer|company_name|business_name|department)/.test(lk)) {
      employer = val;
    } else if (!incomeAmount && /(monthly_income|annual_income|gross_income|net_income|salary|expected_income)/.test(lk)) {
      incomeAmount = val;
    } else if (!category && /(employment_status|customer_category|income_status|applicant_status)/.test(lk)) {
      category = val;
    }
  }

  return {
    occupation: occupation.trim(),
    sourceOfIncome: sourceOfIncome.trim(),
    employer: employer.trim(),
    incomeAmount: incomeAmount.trim(),
    category: category.trim(),
  };
}

function parsePositiveAmount(raw: string): number {
  const num = Number(raw.replace(/[^0-9.]/g, ""));
  return Number.isFinite(num) ? num : 0;
}

/**
 * Classifies an applicant record as an independent Funds Provider / Income Earner
 * OR a Dependent (housewife, unemployed, household member, student, or minor).
 */
export function classifyApplicantIncomeStatus(
  values: Record<string, string>
): DependentClassification {
  const { occupation, sourceOfIncome, employer, incomeAmount, category } =
    pickIncomeFieldsFromValues(values);
  const combined = [occupation, sourceOfIncome, category].filter(Boolean).join(" | ");
  const hasPositiveIncome = parsePositiveAmount(incomeAmount) > 0;

  if (DEPENDENT_MINOR_RE.test(combined) || /minor/i.test(values.account_type || "")) {
    return {
      isDependent: true,
      statusLabel: "Minor / Dependent",
      reason: `Marked as minor (${combined || "account type"})`,
    };
  }
  if (DEPENDENT_HOUSEWIFE_RE.test(combined) && !hasPositiveIncome) {
    return {
      isDependent: true,
      statusLabel: "Housewife / Dependent",
      reason: `Marked as ${occupation || sourceOfIncome || "housewife"}`,
    };
  }
  if (DEPENDENT_STUDENT_RE.test(combined) && !hasPositiveIncome) {
    return {
      isDependent: true,
      statusLabel: "Student / Dependent",
      reason: `Marked as ${occupation || sourceOfIncome || "student"}`,
    };
  }
  if (DEPENDENT_UNEMPLOYED_RE.test(combined) && !hasPositiveIncome) {
    return {
      isDependent: true,
      statusLabel: "Unemployed / Household",
      reason: `Marked as ${occupation || sourceOfIncome || "unemployed / household member"}`,
    };
  }
  if (RETIRED_RE.test(combined) && !hasPositiveIncome) {
    return {
      isDependent: true,
      statusLabel: "Dependent",
      reason: "Retired with no reported income",
    };
  }
  if (
    (!occupation || EMPTY_INCOME_RE.test(occupation)) &&
    (!sourceOfIncome || EMPTY_INCOME_RE.test(sourceOfIncome)) &&
    (!employer || EMPTY_INCOME_RE.test(employer)) &&
    !hasPositiveIncome
  ) {
    return {
      isDependent: true,
      statusLabel: "Dependent",
      reason: "No independent occupation or income source found",
    };
  }

  // Check DOB for minor fallback (< 18 years)
  const dobRaw = (values.date_of_birth || "").trim();
  if (dobRaw) {
    const mIso = dobRaw.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
    const mDmy = dobRaw.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
    let birthYear = 0;
    if (mIso) birthYear = Number(mIso[1]);
    else if (mDmy) birthYear = Number(mDmy[3]);
    if (birthYear > 1900 && new Date().getFullYear() - birthYear < 18) {
      return {
        isDependent: true,
        statusLabel: "Minor / Dependent",
        reason: `Applicant appears under 18 (${dobRaw})`,
      };
    }
  }

  const summary =
    [sourceOfIncome, occupation, employer].find((s) => s && !EMPTY_INCOME_RE.test(s)) ||
    "Reported income";
  return {
    isDependent: false,
    statusLabel: "Income Earner",
    reason: summary,
  };
}

/**
 * Picks the individual's own name (never preferring a combined shared account title when individual name exists).
 */
export function resolveIndividualCustomerName(
  values: Record<string, string>,
  fallback = ""
): string {
  const explicit =
    values.name_as_per_cnic?.trim() ||
    values.customer_name?.trim() ||
    values.applicant_name?.trim() ||
    "";
  if (explicit) return explicit;
  for (const [k, v] of Object.entries(values)) {
    const lk = k.toLowerCase();
    if (
      v?.trim() &&
      /(customer_name|applicant_name|holder_name|name_as_per_cnic|full_name)/.test(lk) &&
      !/(father|mother|husband|kin|nominee|title|branch|bank|employer)/.test(lk)
    ) {
      return v.trim();
    }
  }
  return values.title_of_account?.trim() || fallback;
}

/**
 * Generates separate individual form packets for Joint / Dependent / Joint Minor (Either-or-Survivor) accounts:
 * - Every packet keeps the EXACT shared `title_of_account` from the PDF.
 * - Each packet sets `customer_name` / `name_as_per_cnic` / `label` to that individual's own name.
 * - For the Dependent / Unemployed / Housewife / Student / Minor holder, links their `source_of_income`
 *   (when blank or dependent-only) to the Funds Provider's name & income source.
 */
export function buildJointSeparatePackets<T extends JointPacketRecordInput>(
  records: T[],
  options: {
    mode: JointAccountMode;
    sharedAccountTitle?: string;
    providerRecordId?: string;
  }
): T[] {
  if (records.length < 2 || options.mode === "single") return records;

  const classifications = records.map((r) => ({
    rec: r,
    status: classifyApplicantIncomeStatus(r.values),
  }));

  // Pick provider: explicit override -> first non-dependent income earner -> first record
  let providerEntry = options.providerRecordId
    ? classifications.find((c) => c.rec.id === options.providerRecordId)
    : undefined;
  if (!providerEntry) {
    providerEntry = classifications.find((c) => !c.status.isDependent) || classifications[0];
  }

  const providerName = resolveIndividualCustomerName(
    providerEntry.rec.values,
    providerEntry.rec.customerName || providerEntry.rec.label
  );
  const providerIncome = pickIncomeFieldsFromValues(providerEntry.rec.values);
  const providerSourceText =
    [providerIncome.sourceOfIncome, providerIncome.occupation]
      .find((s) => s && !EMPTY_INCOME_RE.test(s) && !DEPENDENT_UNEMPLOYED_RE.test(s)) ||
    providerIncome.employer ||
    "Income Earner";

  const sharedTitle =
    options.sharedAccountTitle?.trim() ||
    records.find((r) => r.values.title_of_account?.trim())?.values.title_of_account?.trim() ||
    records.map((r) => resolveIndividualCustomerName(r.values, r.label)).join(" & ");

  return classifications.map(({ rec, status }) => {
    const isProvider = rec.id === providerEntry!.rec.id;
    const individualName = resolveIndividualCustomerName(rec.values, rec.customerName || rec.label);
    const nextValues: Record<string, string> = {
      ...rec.values,
      title_of_account: sharedTitle,
      name_as_per_cnic: individualName,
    };

    // Preserve any dynamic excel customer/applicant name columns without overwriting account title
    for (const key of Object.keys(nextValues)) {
      const lk = key.toLowerCase();
      if (
        /(title_of_account|account_title|ac_title|a_c_title)/.test(lk)
      ) {
        nextValues[key] = sharedTitle;
      } else if (
        /(customer_name|applicant_name|holder_name|name_as_per_cnic)/.test(lk) &&
        !/(father|mother|husband|kin|nominee|branch|bank|employer)/.test(lk)
      ) {
        nextValues[key] = individualName;
      }
    }

    const updatedStatus: DependentClassification = isProvider
      ? {
          isDependent: false,
          statusLabel: "Funds Provider",
          reason: providerSourceText,
        }
      : {
          ...status,
          isDependent: true,
          statusLabel:
            options.mode === "joint-minor-eos" && status.statusLabel === "Dependent"
              ? "Minor / Dependent"
              : status.statusLabel === "Income Earner"
              ? "Dependent"
              : status.statusLabel,
        };

    // On dependent / minor packet, link income source to Funds Provider when own income is missing or dependent
    if (!isProvider) {
      const ownIncome = pickIncomeFieldsFromValues(rec.values);
      const dependentSourceNote = `Dependent on ${providerName} (${providerSourceText})`;
      const needsProviderLink =
        !ownIncome.sourceOfIncome ||
        EMPTY_INCOME_RE.test(ownIncome.sourceOfIncome) ||
        DEPENDENT_HOUSEWIFE_RE.test(ownIncome.sourceOfIncome) ||
        DEPENDENT_STUDENT_RE.test(ownIncome.sourceOfIncome) ||
        DEPENDENT_MINOR_RE.test(ownIncome.sourceOfIncome) ||
        DEPENDENT_UNEMPLOYED_RE.test(ownIncome.sourceOfIncome);

      if (needsProviderLink) {
        nextValues.source_of_income = dependentSourceNote;
        nextValues.source_of_funds = dependentSourceNote;
        for (const key of Object.keys(nextValues)) {
          const lk = key.toLowerCase();
          if (/(source_of_income|source_of_fund|income_source|fund_source|funds_source)/.test(lk)) {
            nextValues[key] = dependentSourceNote;
          }
        }
      }
      if (!ownIncome.occupation && options.mode === "joint-minor-eos") {
        nextValues.occupation = "Minor";
      }
      nextValues.funds_provider_name = providerName;
      nextValues.funds_provider_source = providerSourceText;
    }

    const badgeText =
      options.mode === "joint-minor-eos"
        ? isProvider
          ? "Guardian / Funds Provider"
          : "Minor (Either-or-Survivor)"
        : isProvider
        ? "Funds Provider"
        : updatedStatus.statusLabel;

    return {
      ...rec,
      label: `${individualName} · ${badgeText}`,
      accountTitle: sharedTitle,
      customerName: individualName,
      incomeStatus: updatedStatus,
      jointAccountMode: options.mode,
      fundsProviderName: isProvider ? individualName : providerName,
      fundsProviderSource: providerSourceText,
      values: nextValues,
    };
  });
}

function detectRoleFromHeaderText(text: string): ApplicantRole | null {
  const n = normalizeForMatching(text).toLowerCase();
  if (!n) return null;

  if (
    /(authorized\s+signatory|authorised\s+signatory|signatory\s*#?\s*\d|مجاز\s*دستخط)/.test(n)
  ) {
    return "Authorized Signatory";
  }
  if (
    /(joint\s+applicant\s*(?:no\.?\s*)?3|3rd\s+(?:applicant|holder|account\s+holder)|third\s+(?:applicant|holder)|applicant\s*[-#:]?\s*3\b|تیسرا\s*کھاتہ|تیسرا\s*درخواست)/.test(
      n
    )
  ) {
    return "Joint Applicant 3";
  }
  if (
    /(joint\s+applicant\s*(?:no\.?\s*)?2|2nd\s+(?:applicant|holder|account\s+holder)|second\s+(?:applicant|holder)|co[\s-]?applicant|joint\s+holder\s*2|applicant\s*[-#:]?\s*2\b|مشترکہ\s*درخواست|دوسرا\s*کھاتہ|دوسرا\s*درخواست)/.test(
      n
    )
  ) {
    return "Joint Applicant 2";
  }
  if (
    /(primary\s+applicant|1st\s+(?:applicant|holder|account\s+holder)|first\s+(?:applicant|holder)|main\s+applicant|applicant\s*[-#:]?\s*1\b|پہلا\s*کھاتہ|اول\s*درخواست)/.test(
      n
    )
  ) {
    return "Primary Applicant";
  }
  return null;
}

function isDeclarationOrKinSection(section: string): boolean {
  const s = normalizeForMatching(section).toLowerCase();
  return /(declaration|fatca|crs|next of kin|nominee|specimen|branch use)/.test(s);
}

function isIdentityLabel(label: string): boolean {
  const l = normalizeForMatching(label).toLowerCase();
  return /(identity\s*no|identity\s*number|\bcnic\b|\bsnic\b|\bnic\b|شناختی)/.test(l) &&
    !/(issue|expiry|exp|valid|next of kin|nominee|father|mother)/.test(l);
}

function normalizeCnicDigits(raw: string): string {
  return raw.replace(/\D/g, "");
}

function buildSubDocument(
  base: ParsedPdfDocument,
  pairs: FormKeyValuePair[],
  lines: PdfLine[],
  segments: PdfLine[]
): ParsedPdfDocument {
  return {
    ...base,
    pairs,
    lines,
    segments,
    fullText: lines.map((l) => l.text).join("\n"),
  };
}

/**
 * Splits a multi-person / joint Account Opening Form PDF into separate applicant records
 * while preserving shared account-level details (Account Title, Account #, IBAN, Branch, Account Type, Date)
 * and classifying each applicant as Funds Provider / Income Earner vs Dependent / Minor.
 *
 * Detection handles TWO real-world patterns:
 * 1. Explicit headers ("Joint Applicant 2", "Co-Applicant", "2nd Holder", "Authorized Signatory", Urdu equivalents).
 * 2. Repeated distinct CNIC blocks across separate pages/sections (ignoring Declaration & Next-of-Kin repeats).
 */
export function extractAllApplicantsFromDocument(
  doc: ParsedPdfDocument,
  template: SheetTemplate,
  learnedRules: LearnedRule[] = [],
  defaultRole: ApplicantRole = "Primary Applicant",
  customSynonyms: CustomSynonymEntry[] = [],
  aiConfig: AiMiniToolsConfig = DEFAULT_AI_TOOLS_CONFIG
): DetectedApplicantExtraction[] {
  const fullExtraction = extractFieldsFromDocument(
    doc,
    template,
    learnedRules,
    customSynonyms,
    aiConfig
  );
  const sharedAccountTitle = (fullExtraction.rowValues.title_of_account || "").trim();

  // Strategy 1: Explicit role markers found in PDF section headers or standalone lines
  const lineRoleMarkers: { page: number; y: number; role: ApplicantRole }[] = [];
  const seenRolePage = new Set<string>();

  for (const line of doc.lines) {
    if (line.text.length > 90) continue;
    const role = detectRoleFromHeaderText(line.text);
    if (!role) continue;
    const key = `${line.page}:${role}`;
    if (seenRolePage.has(key)) continue;
    seenRolePage.add(key);
    lineRoleMarkers.push({ page: line.page, y: line.y, role });
  }

  const distinctMarkerRoles = new Set(lineRoleMarkers.map((m) => m.role));

  if (distinctMarkerRoles.size >= 2) {
    const sortedMarkers = [...lineRoleMarkers].sort((a, b) =>
      a.page !== b.page ? a.page - b.page : b.y - a.y
    );

    const groupedPairs = new Map<ApplicantRole, FormKeyValuePair[]>();
    const groupedLines = new Map<ApplicantRole, PdfLine[]>();
    const groupedSegments = new Map<ApplicantRole, PdfLine[]>();

    const resolveRoleAt = (page: number, y: number): ApplicantRole => {
      let current: ApplicantRole = sortedMarkers[0].role;
      for (const mk of sortedMarkers) {
        if (mk.page < page || (mk.page === page && mk.y >= y - 4)) {
          current = mk.role;
        } else {
          break;
        }
      }
      return current;
    };

    for (const p of doc.pairs) {
      const r = detectRoleFromHeaderText(p.section) || resolveRoleAt(p.page, p.y);
      const list = groupedPairs.get(r) || [];
      list.push(p);
      groupedPairs.set(r, list);
    }
    for (const l of doc.lines) {
      const r = resolveRoleAt(l.page, l.y);
      const list = groupedLines.get(r) || [];
      list.push(l);
      groupedLines.set(r, list);
    }
    for (const s of doc.segments) {
      const r = resolveRoleAt(s.page, s.y);
      const list = groupedSegments.get(r) || [];
      list.push(s);
      groupedSegments.set(r, list);
    }

    const orderedRoles: ApplicantRole[] = [
      "Primary Applicant",
      "Joint Applicant 2",
      "Joint Applicant 3",
      "Authorized Signatory",
    ].filter((r) => groupedPairs.has(r as ApplicantRole) || groupedLines.has(r as ApplicantRole)) as ApplicantRole[];

    const results: DetectedApplicantExtraction[] = [];
    for (const role of orderedRoles) {
      const pList = groupedPairs.get(role) || [];
      const lList = groupedLines.get(role) || [];
      const sList = groupedSegments.get(role) || [];
      if (pList.length < 2 && lList.length < 3) continue;

      const subDoc = buildSubDocument(doc, pList, lList, sList);
      const ext = extractFieldsFromDocument(
        subDoc,
        template,
        learnedRules,
        customSynonyms,
        aiConfig
      );

      // Preserve individual's own CNIC name before inheriting shared account title
      const ownName = resolveIndividualCustomerName(ext.rowValues, role);

      // Inherit shared account-level fields (Title, Account #, IBAN, Branch, Opening Date, etc.)
      const mergedFields = ext.fields.map((f) => {
        if (f.key === "title_of_account" && sharedAccountTitle) {
          return { ...f, value: sharedAccountTitle, originalValue: sharedAccountTitle };
        }
        if (SHARED_ACCOUNT_KEYS.has(f.key) && !f.value.trim()) {
          const sharedVal = fullExtraction.rowValues[f.key] ?? "";
          if (sharedVal.trim()) {
            return { ...f, value: sharedVal, source: "heuristic" as const, originalValue: sharedVal };
          }
        }
        return f;
      });

      const mergedRowValues = { ...ext.rowValues };
      if (sharedAccountTitle) mergedRowValues.title_of_account = sharedAccountTitle;
      if (ownName && ownName !== role) mergedRowValues.name_as_per_cnic = ownName;
      for (const k of SHARED_ACCOUNT_KEYS) {
        if (!(mergedRowValues[k] ?? "").trim() && (fullExtraction.rowValues[k] ?? "").trim()) {
          mergedRowValues[k] = fullExtraction.rowValues[k];
        }
      }

      const filledCount = mergedFields.filter((f) => f.value.trim()).length;
      if (filledCount === 0) continue;

      const pageNums = [...new Set([...pList.map((p) => p.page), ...lList.map((l) => l.page)])].sort((a, b) => a - b);
      const incomeStatus = classifyApplicantIncomeStatus(mergedRowValues);

      results.push({
        role,
        label: ownName || mergedRowValues.title_of_account || role,
        accountTitle: sharedAccountTitle || mergedRowValues.title_of_account,
        customerName: ownName,
        incomeStatus,
        extraction: {
          ...ext,
          fields: mergedFields,
          rowValues: mergedRowValues,
        },
        pageNumbers: pageNums,
      });
    }

    if (results.length >= 2) {
      return results;
    }
  }

  // Strategy 2: Repeated distinct 13-digit CNIC blocks across pages (excluding Declaration / Next of Kin)
  const cnicAnchors: { page: number; y: number; digits: string }[] = [];
  const seenDigits = new Set<string>();

  for (const p of doc.pairs) {
    if (isDeclarationOrKinSection(p.section)) continue;
    if (!isIdentityLabel(p.label)) continue;
    const digits = normalizeCnicDigits(p.value);
    if (digits.length === 13 && !seenDigits.has(digits)) {
      seenDigits.add(digits);
      cnicAnchors.push({ page: p.page, y: p.y, digits });
    }
  }

  if (cnicAnchors.length >= 2 && doc.pageCount >= 2) {
    const distinctPages = new Set(cnicAnchors.map((a) => a.page));
    if (distinctPages.size >= 2) {
      const sortedPages = [...distinctPages].sort((a, b) => a - b);
      const roleOrder: ApplicantRole[] = [
        "Primary Applicant",
        "Joint Applicant 2",
        "Joint Applicant 3",
        "Authorized Signatory",
      ];

      const results: DetectedApplicantExtraction[] = [];
      for (let i = 0; i < sortedPages.length && i < roleOrder.length; i++) {
        const startPage = i === 0 ? 1 : sortedPages[i];
        const endPage = i + 1 < sortedPages.length ? sortedPages[i + 1] - 1 : doc.pageCount;

        const pList = doc.pairs.filter((p) => p.page >= startPage && p.page <= endPage);
        const lList = doc.lines.filter((l) => l.page >= startPage && l.page <= endPage);
        const sList = doc.segments.filter((s) => s.page >= startPage && s.page <= endPage);

        const subDoc = buildSubDocument(doc, pList, lList, sList);
        const ext = extractFieldsFromDocument(
          subDoc,
          template,
          learnedRules,
          customSynonyms,
          aiConfig
        );

        const ownName = resolveIndividualCustomerName(ext.rowValues, roleOrder[i]);
        const mergedRowValues = { ...ext.rowValues };
        if (sharedAccountTitle) mergedRowValues.title_of_account = sharedAccountTitle;
        if (ownName && ownName !== roleOrder[i]) mergedRowValues.name_as_per_cnic = ownName;

        const mergedFields = ext.fields.map((f) => {
          if (f.key === "title_of_account" && sharedAccountTitle) {
            return { ...f, value: sharedAccountTitle, originalValue: sharedAccountTitle };
          }
          if (SHARED_ACCOUNT_KEYS.has(f.key) && !f.value.trim()) {
            const sharedVal = fullExtraction.rowValues[f.key] ?? "";
            if (sharedVal.trim()) {
              mergedRowValues[f.key] = sharedVal;
              return { ...f, value: sharedVal, originalValue: sharedVal };
            }
          }
          return f;
        });

        const pages: number[] = [];
        for (let pg = startPage; pg <= endPage; pg++) pages.push(pg);
        const role = roleOrder[i];
        const incomeStatus = classifyApplicantIncomeStatus(mergedRowValues);

        results.push({
          role,
          label: ownName || mergedRowValues.title_of_account || role,
          accountTitle: sharedAccountTitle || mergedRowValues.title_of_account,
          customerName: ownName,
          incomeStatus,
          extraction: {
            ...ext,
            fields: mergedFields,
            rowValues: mergedRowValues,
          },
          pageNumbers: pages,
        });
      }

      if (results.length >= 2) {
        return results;
      }
    }
  }

  // Default single-applicant document
  const allPages = Array.from({ length: Math.max(1, doc.pageCount) }, (_, i) => i + 1);
  const singleCustomerName = resolveIndividualCustomerName(fullExtraction.rowValues, defaultRole);
  return [
    {
      role: defaultRole,
      label: fullExtraction.rowValues.title_of_account || fullExtraction.rowValues.vendor || defaultRole,
      accountTitle: sharedAccountTitle || fullExtraction.rowValues.title_of_account,
      customerName: singleCustomerName,
      incomeStatus: classifyApplicantIncomeStatus(fullExtraction.rowValues),
      extraction: fullExtraction,
      pageNumbers: allPages,
    },
  ];
}
