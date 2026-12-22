import type {
  AiMiniToolsConfig,
  ApplicantRole,
  CustomSynonymEntry,
  ExtractionResult,
  FormKeyValuePair,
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
}

const SHARED_ACCOUNT_KEYS = new Set([
  "account_number",
  "iban",
  "account_type",
  "currency",
  "opening_date",
  "opening_officer",
  "branch",
  "referral_type",
  "operation_mode",
  "mode_of_transactions",
  "purpose_of_account",
  "cheque_book",
]);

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
 * while preserving shared account-level details (Account #, IBAN, Branch, Account Type, Date).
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

  // Strategy 1: Explicit role markers found in PDF section headers or standalone lines
  const lineRoleMarkers: { page: number; y: number; role: ApplicantRole }[] = [];
  const seenRolePage = new Set<string>();

  for (const line of doc.lines) {
    // Skip very long narrative sentences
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
    // Sort in reading order (page asc, y desc since PDF origin is bottom-left)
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

      // Inherit shared account-level fields (Account #, IBAN, Branch, Opening Date, etc.) when missing on Joint blocks
      const mergedFields = ext.fields.map((f) => {
        if (SHARED_ACCOUNT_KEYS.has(f.key) && !f.value.trim()) {
          const sharedVal = fullExtraction.rowValues[f.key] ?? "";
          if (sharedVal.trim()) {
            return { ...f, value: sharedVal, source: "heuristic" as const, originalValue: sharedVal };
          }
        }
        return f;
      });

      const mergedRowValues = { ...ext.rowValues };
      for (const k of SHARED_ACCOUNT_KEYS) {
        if (!(mergedRowValues[k] ?? "").trim() && (fullExtraction.rowValues[k] ?? "").trim()) {
          mergedRowValues[k] = fullExtraction.rowValues[k];
        }
      }

      const filledCount = mergedFields.filter((f) => f.value.trim()).length;
      if (filledCount === 0) continue;

      const pageNums = [...new Set([...pList.map((p) => p.page), ...lList.map((l) => l.page)])].sort((a, b) => a - b);
      const personName = mergedRowValues.title_of_account || mergedRowValues.name_as_per_cnic || role;

      results.push({
        role,
        label: personName,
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

        const mergedRowValues = { ...ext.rowValues };
        const mergedFields = ext.fields.map((f) => {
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

        results.push({
          role,
          label: mergedRowValues.title_of_account || mergedRowValues.name_as_per_cnic || role,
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
  return [
    {
      role: defaultRole,
      label: fullExtraction.rowValues.title_of_account || fullExtraction.rowValues.vendor || defaultRole,
      extraction: fullExtraction,
      pageNumbers: allPages,
    },
  ];
}
