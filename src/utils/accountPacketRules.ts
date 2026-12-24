import type { AnalyzedSheetInfo } from "../types";

export type AccountPacketType = "asaan" | "business" | "salaried" | "joint-minor-eos" | "remittance";
export type AccountCategory = "auto" | "current" | "saving";
export type ResolvedAccountCategory = "current" | "saving";

export interface PacketOptionalFlags {
  signDiffer: boolean;
  naSignDeclaration: boolean;
  /** "auto" checks the Funds Provider's occupation / income source */
  providerIsBusiness: "auto" | "yes" | "no";
}

export interface PacketChecklistItem {
  id: string;
  label: string;
  roleScope: "all" | "provider" | "dependent";
  optional?: boolean;
  matchedSheets: string[];
  found: boolean;
}

export interface PacketTypeCustomOverride {
  includeSheets: string[];
  excludeSheets: string[];
}

export type PacketOverridesByType = Partial<Record<AccountPacketType, PacketTypeCustomOverride>>;

const PACKET_OVERRIDES_STORAGE_KEY = "sheetbridge_packet_overrides_v1";

export function loadPacketOverrides(): PacketOverridesByType {
  try {
    const raw = localStorage.getItem(PACKET_OVERRIDES_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === "object" ? parsed : {};
  } catch {
    return {};
  }
}

export function savePacketOverrides(overrides: PacketOverridesByType): void {
  try {
    localStorage.setItem(PACKET_OVERRIDES_STORAGE_KEY, JSON.stringify(overrides));
  } catch {
    // Ignore storage quota errors
  }
}

export interface ResolvedAccountPacket {
  effectivePacketType: AccountPacketType;
  effectiveCategory: ResolvedAccountCategory;
  effectiveProviderIsBusiness: boolean;
  defaultSelectedSheets: Set<string>;
  allSelectedSheets: Set<string>;
  providerSheets: string[];
  dependentSheets: string[];
  checklist: PacketChecklistItem[];
}

export const ACCOUNT_PACKET_LABELS: Record<AccountPacketType, string> = {
  asaan: "Asaan Account",
  business: "Business / Self-Employed",
  salaried: "Salaried / Govt Employee",
  "joint-minor-eos": "Joint Minor / Dependent (E/S)",
  remittance: "Home Remittance",
};

function normSheet(name: string): string {
  return name
    .toLowerCase()
    .replace(/[_()\[\]\-–—/&.,]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function isKfsAcknowledgement(n: string): boolean {
  return /\bkfs\b/.test(n) && /(acknowl|aknowl|aknw|ack\b|receipt|undertak)/.test(n);
}

function isKfsSheet(n: string): boolean {
  if (isKfsAcknowledgement(n)) return false;
  return /\b(kfs|key\s*fact)\b/.test(n);
}

function isSignDifferSheet(n: string): boolean {
  return /(sign|signature|sig)\s*(diff|differ|difference|mismatch|variation|vary)/.test(n);
}

function isNaSignSheet(n: string): boolean {
  return (
    (/\b(n\s*\/?\s*a|na|non\s*sign|not\s*applicable|thumb|illiterate)\b/.test(n) &&
      /(sign|signature|decl|undertak|cnic)/.test(n)) ||
    /\bna\s+sign\b/.test(n)
  );
}

function isRemittanceSheet(n: string): boolean {
  return /(remit|remittance|e\s*remit)/.test(n);
}

function isTermsSheet(n: string): boolean {
  return /\b(terms|conditions|t\s*c|t&c|tnc)\b/.test(n);
}

function isVisitReportSheet(n: string): boolean {
  return /(visit\s*report|site\s*visit|business\s*visit|verification\s*report|\bvisit\b)/.test(n);
}

function isFatcaSheet(n: string): boolean {
  return /\bfatca\b/.test(n);
}

function isCrsSheet(n: string): boolean {
  return /\bcrs\b/.test(n);
}

function isPepSheet(n: string): boolean {
  return /\bpep\b|politically\s*exposed/.test(n);
}

function isAsaanApplication(n: string): boolean {
  return /\b(asaan|assan|asan)\b/.test(n) && /(app|application|form|open)/.test(n);
}

function isAsaanDeclaration(n: string): boolean {
  return /\b(asaan|assan|asan)\b/.test(n) && /(decl|declara|undertak|self)/.test(n);
}

function isFundsProviderApplication(n: string): boolean {
  return /(funds?\s*provider|provider\s*app|funds?\s*by\s*family|family\s*funds?)/.test(n);
}

function isSoleProprietorApplication(n: string): boolean {
  return /(sole\s*prop|proprietor|business\s*app|self\s*emp)/.test(n) && !isVisitReportSheet(n);
}

function isUnemployedStudentDeclaration(n: string): boolean {
  return /(unemploy|student|house\s*wife|housewife|household|minor|dependent)/.test(n) &&
    /(decl|declara|form|undertak|self|app)/.test(n);
}

function isGeneralSelfDeclaration(n: string): boolean {
  if (
    isAsaanDeclaration(n) ||
    isRemittanceSheet(n) ||
    isNaSignSheet(n) ||
    isSignDifferSheet(n) ||
    isUnemployedStudentDeclaration(n)
  ) {
    return false;
  }
  return /(self\s*decl|self\s*declara|\bdeclaration\b)/.test(n);
}

function isKfsMatchingCategory(n: string, category: ResolvedAccountCategory): "exact" | "generic" | "none" {
  if (!isKfsSheet(n)) return "none";
  const hasCurrent = /\b(current|curr|ca\b)\b/.test(n);
  const hasSaving = /\b(saving|savings|sav|pls|sb\b)\b/.test(n);
  if (category === "current") {
    if (hasCurrent) return "exact";
    if (!hasSaving) return "generic";
    return "none";
  }
  if (hasSaving) return "exact";
  if (!hasCurrent) return "generic";
  return "none";
}

function matchKfsSheets(sheets: { raw: string; norm: string }[], category: ResolvedAccountCategory): string[] {
  const exact = sheets.filter((s) => isKfsMatchingCategory(s.norm, category) === "exact").map((s) => s.raw);
  if (exact.length > 0) return exact;
  return sheets.filter((s) => isKfsMatchingCategory(s.norm, category) === "generic").map((s) => s.raw);
}

function matchSheetsByPredicate(
  sheets: { raw: string; norm: string }[],
  pred: (norm: string) => boolean
): string[] {
  return sheets.filter((s) => pred(s.norm)).map((s) => s.raw);
}

/**
 * Infers Current vs Saving category from extracted PDF values (`account_type`, `product`, etc.).
 */
export function detectAccountCategory(values: Record<string, string>): ResolvedAccountCategory {
  const haystack = [
    values.account_type || "",
    values.product_name || "",
    values.account_category || "",
    values.title_of_account || "",
  ]
    .join(" ")
    .toLowerCase();

  if (/\b(saving|savings|pls|profit\s*and\s*loss|savings\s*account)\b/.test(haystack)) {
    return "saving";
  }
  return "current";
}

/**
 * Infers whether the applicant / funds provider is Business or Self-Employed.
 */
export function detectProviderIsBusiness(values: Record<string, string>): boolean {
  const haystack = [
    values.occupation || "",
    values.profession || "",
    values.source_of_income || "",
    values.source_of_funds || "",
    values.business_nature || "",
    values.customer_type || "",
    values.employment_status || "",
  ]
    .join(" ")
    .toLowerCase();

  if (/(govt|government|salaried|salary|civil\s*servant|pension|employee|officer|clerk|teacher|army|police)/.test(haystack)) {
    return false;
  }
  return /(business|self\s*-?\s*employ|sole\s*prop|proprietor|trader|shop|merchant|store|contractor|agriculture|farming|landlord|commission|freelanc|vendor|dealer|workshop|transport)/.test(
    haystack
  );
}

/**
 * Auto-detects the most appropriate Account Packet Type from the extracted PDF values
 * and whether multiple joint/dependent applicants are active.
 */
export function detectAccountPacketType(
  values: Record<string, string>,
  isJointOrMinor: boolean
): AccountPacketType {
  if (isJointOrMinor) return "joint-minor-eos";

  const combined = Object.entries(values)
    .filter(([k]) => /(account_type|product|category|occupation|source_of_income|source_of_fund|employment|profession)/.test(k.toLowerCase()))
    .map(([, v]) => v || "")
    .join(" ")
    .toLowerCase();

  if (/\b(home\s*remit|remittance|e[\s-]*remit)\b/.test(combined)) return "remittance";
  if (/\b(asaan|assan|asan)\b/.test(combined)) return "asaan";
  if (/\b(minor|either\s*or\s*survivor|joint\s*minor)\b/.test(combined)) return "joint-minor-eos";
  if (detectProviderIsBusiness(values)) return "business";
  if (/(govt|government|salaried|salary|employee|pension)/.test(combined)) return "salaried";
  return "asaan";
}

interface RuleEntry {
  id: string;
  label: string;
  roleScope: "all" | "provider" | "dependent";
  optional?: boolean;
  resolve: (sheets: { raw: string; norm: string }[], cat: ResolvedAccountCategory) => string[];
}

function buildOptionalRules(flags: PacketOptionalFlags): RuleEntry[] {
  const out: RuleEntry[] = [];
  if (flags.signDiffer) {
    out.push({
      id: "sign_differ",
      label: "Sign Differ Declaration",
      roleScope: "all",
      optional: true,
      resolve: (sheets) => matchSheetsByPredicate(sheets, isSignDifferSheet),
    });
  }
  if (flags.naSignDeclaration) {
    out.push({
      id: "na_sign",
      label: "N/A Sign Declaration",
      roleScope: "all",
      optional: true,
      resolve: (sheets) => matchSheetsByPredicate(sheets, isNaSignSheet),
    });
  }
  return out;
}

function buildBusinessRuleEntries(roleScope: "all" | "provider"): RuleEntry[] {
  return [
    {
      id: `${roleScope}_self_decl`,
      label: "Self Declaration",
      roleScope,
      resolve: (sheets) => matchSheetsByPredicate(sheets, isGeneralSelfDeclaration),
    },
    {
      id: `${roleScope}_sole_prop_app`,
      label: "Sole Proprietor / Business Application",
      roleScope,
      resolve: (sheets) => matchSheetsByPredicate(sheets, isSoleProprietorApplication),
    },
    {
      id: `${roleScope}_fatca`,
      label: "FATCA",
      roleScope,
      resolve: (sheets) => matchSheetsByPredicate(sheets, isFatcaSheet),
    },
    {
      id: `${roleScope}_crs`,
      label: "CRS",
      roleScope,
      resolve: (sheets) => matchSheetsByPredicate(sheets, isCrsSheet),
    },
    {
      id: `${roleScope}_pep`,
      label: "PEP",
      roleScope,
      resolve: (sheets) => matchSheetsByPredicate(sheets, isPepSheet),
    },
    {
      id: `${roleScope}_kfs`,
      label: "KFS",
      roleScope,
      resolve: matchKfsSheets,
    },
    {
      id: `${roleScope}_kfs_ack`,
      label: "KFS Acknowledgement",
      roleScope,
      resolve: (sheets) => matchSheetsByPredicate(sheets, isKfsAcknowledgement),
    },
    {
      id: `${roleScope}_terms`,
      label: "Terms & Conditions",
      roleScope,
      resolve: (sheets) => matchSheetsByPredicate(sheets, isTermsSheet),
    },
    {
      id: `${roleScope}_visit_report`,
      label: "Visit Report",
      roleScope,
      resolve: (sheets) => matchSheetsByPredicate(sheets, isVisitReportSheet),
    },
  ];
}

/**
 * Resolves the exact Excel sheets/forms to check for each account type, category (Current/Saving),
 * optional declarations (Sign Differ / N/A Sign), and Funds Provider vs Dependent packet split.
 */
export function resolveAccountPacketSheets(
  allSheets: AnalyzedSheetInfo[],
  masterSheetName: string,
  options: {
    packetType: AccountPacketType;
    category: AccountCategory;
    flags: PacketOptionalFlags;
    primaryValues?: Record<string, string>;
    providerValues?: Record<string, string>;
    customOverride?: PacketTypeCustomOverride;
  }
): ResolvedAccountPacket {
  const formSheets = allSheets
    .filter((s) => s.name !== masterSheetName)
    .map((s) => ({ raw: s.name, norm: normSheet(s.name) }));

  const effectiveCategory: ResolvedAccountCategory =
    options.category === "auto"
      ? detectAccountCategory(options.providerValues || options.primaryValues || {})
      : options.category;

  const effectiveProviderIsBusiness =
    options.flags.providerIsBusiness === "yes"
      ? true
      : options.flags.providerIsBusiness === "no"
      ? false
      : detectProviderIsBusiness(options.providerValues || options.primaryValues || {});

  const kfsLabel = `KFS (${effectiveCategory === "saving" ? "Saving" : "Current"})`;

  let rules: RuleEntry[] = [];

  if (options.packetType === "asaan") {
    rules = [
      {
        id: "asaan_app",
        label: "Asaan Account Application",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isAsaanApplication),
      },
      {
        id: "asaan_decl",
        label: "Asaan Account Declaration",
        roleScope: "all",
        resolve: (sheets) => {
          const exact = matchSheetsByPredicate(sheets, isAsaanDeclaration);
          if (exact.length > 0) return exact;
          return matchSheetsByPredicate(sheets, isGeneralSelfDeclaration);
        },
      },
      {
        id: "asaan_terms",
        label: "Terms & Conditions",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isTermsSheet),
      },
      {
        id: "asaan_kfs",
        label: kfsLabel,
        roleScope: "all",
        resolve: matchKfsSheets,
      },
      {
        id: "asaan_kfs_ack",
        label: "KFS Acknowledgement",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isKfsAcknowledgement),
      },
    ];
  } else if (options.packetType === "business") {
    rules = buildBusinessRuleEntries("all").map((r) =>
      r.id.endsWith("_kfs") ? { ...r, label: kfsLabel } : r
    );
  } else if (options.packetType === "salaried") {
    // Govt employee / salaried: NO visit report, NO self-employed declaration
    rules = [
      {
        id: "sal_pep",
        label: "PEP",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isPepSheet),
      },
      {
        id: "sal_fatca",
        label: "FATCA",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isFatcaSheet),
      },
      {
        id: "sal_crs",
        label: "CRS",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isCrsSheet),
      },
      {
        id: "sal_kfs",
        label: kfsLabel,
        roleScope: "all",
        resolve: matchKfsSheets,
      },
      {
        id: "sal_kfs_ack",
        label: "KFS Acknowledgement",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isKfsAcknowledgement),
      },
      {
        id: "sal_terms",
        label: "Terms & Conditions",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isTermsSheet),
      },
    ];
  } else if (options.packetType === "remittance") {
    // Home Remittance / e-Remittance packet: Remittance sheets + KFS + Terms + FATCA/CRS/PEP
    rules = [
      {
        id: "remit_app",
        label: "Home Remittance / e-Remittance Form",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isRemittanceSheet),
      },
      {
        id: "remit_pep",
        label: "PEP",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isPepSheet),
      },
      {
        id: "remit_fatca",
        label: "FATCA",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isFatcaSheet),
      },
      {
        id: "remit_crs",
        label: "CRS",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isCrsSheet),
      },
      {
        id: "remit_kfs",
        label: kfsLabel,
        roleScope: "all",
        resolve: matchKfsSheets,
      },
      {
        id: "remit_kfs_ack",
        label: "KFS Acknowledgement",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isKfsAcknowledgement),
      },
      {
        id: "remit_terms",
        label: "Terms & Conditions",
        roleScope: "all",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isTermsSheet),
      },
    ];
  } else {
    // Joint Minor / Either-or-Survivor / Dependent
    const providerRules: RuleEntry[] = [
      {
        id: "joint_provider_app",
        label: "Application by Funds Provider",
        roleScope: "provider",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isFundsProviderApplication),
      },
      ...(effectiveProviderIsBusiness
        ? buildBusinessRuleEntries("provider").map((r) =>
            r.id.endsWith("_kfs") ? { ...r, label: kfsLabel } : r
          )
        : [
            {
              id: "joint_provider_pep",
              label: "PEP (Provider)",
              roleScope: "provider" as const,
              resolve: (sheets: { raw: string; norm: string }[]) => matchSheetsByPredicate(sheets, isPepSheet),
            },
            {
              id: "joint_provider_fatca",
              label: "FATCA (Provider)",
              roleScope: "provider" as const,
              resolve: (sheets: { raw: string; norm: string }[]) => matchSheetsByPredicate(sheets, isFatcaSheet),
            },
            {
              id: "joint_provider_crs",
              label: "CRS (Provider)",
              roleScope: "provider" as const,
              resolve: (sheets: { raw: string; norm: string }[]) => matchSheetsByPredicate(sheets, isCrsSheet),
            },
            {
              id: "joint_provider_kfs",
              label: `${kfsLabel} (Provider)`,
              roleScope: "provider" as const,
              resolve: matchKfsSheets,
            },
            {
              id: "joint_provider_kfs_ack",
              label: "KFS Acknowledgement (Provider)",
              roleScope: "provider" as const,
              resolve: (sheets: { raw: string; norm: string }[]) => matchSheetsByPredicate(sheets, isKfsAcknowledgement),
            },
            {
              id: "joint_provider_terms",
              label: "Terms & Conditions (Provider)",
              roleScope: "provider" as const,
              resolve: (sheets: { raw: string; norm: string }[]) => matchSheetsByPredicate(sheets, isTermsSheet),
            },
          ]),
    ];

    const dependentRules: RuleEntry[] = [
      {
        id: "joint_dep_decl",
        label: "Declaration (Unemployed / Student)",
        roleScope: "dependent",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isUnemployedStudentDeclaration),
      },
      {
        id: "joint_dep_fatca",
        label: "FATCA (Dependent)",
        roleScope: "dependent",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isFatcaSheet),
      },
      {
        id: "joint_dep_crs",
        label: "CRS (Dependent)",
        roleScope: "dependent",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isCrsSheet),
      },
      {
        id: "joint_dep_pep",
        label: "PEP (Dependent)",
        roleScope: "dependent",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isPepSheet),
      },
      {
        id: "joint_dep_kfs",
        label: `${kfsLabel} (Dependent)`,
        roleScope: "dependent",
        resolve: matchKfsSheets,
      },
      {
        id: "joint_dep_kfs_ack",
        label: "KFS Acknowledgement (Dependent)",
        roleScope: "dependent",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isKfsAcknowledgement),
      },
      {
        id: "joint_dep_terms",
        label: "Terms & Conditions (Dependent)",
        roleScope: "dependent",
        resolve: (sheets) => matchSheetsByPredicate(sheets, isTermsSheet),
      },
    ];

    rules = [...providerRules, ...dependentRules];
  }

  rules = [...rules, ...buildOptionalRules(options.flags)];

  const allSelectedSheets = new Set<string>();
  const providerSet = new Set<string>();
  const dependentSet = new Set<string>();
  const checklist: PacketChecklistItem[] = [];

  for (const rule of rules) {
    const matched = rule.resolve(formSheets, effectiveCategory);
    for (const s of matched) {
      allSelectedSheets.add(s);
      if (rule.roleScope === "all" || rule.roleScope === "provider") providerSet.add(s);
      if (rule.roleScope === "all" || rule.roleScope === "dependent") dependentSet.add(s);
    }
    checklist.push({
      id: rule.id,
      label: rule.label,
      roleScope: rule.roleScope,
      optional: rule.optional,
      matchedSheets: matched,
      found: matched.length > 0,
    });
  }

  const defaultSelectedSheets = new Set(allSelectedSheets);
  const existingFormNames = new Set(formSheets.map((s) => s.raw));

  // Apply optional per-type custom include/exclude overrides
  const override = options.customOverride;
  if (override) {
    for (const excl of override.excludeSheets || []) {
      allSelectedSheets.delete(excl);
      providerSet.delete(excl);
      dependentSet.delete(excl);
    }
    for (const incl of override.includeSheets || []) {
      if (!existingFormNames.has(incl)) continue;
      allSelectedSheets.add(incl);
      providerSet.add(incl);
      dependentSet.add(incl);
    }
  }

  // Keep original Excel tab order
  const orderedNames = allSheets.map((s) => s.name);
  const providerSheets = orderedNames.filter((n) => providerSet.has(n));
  const dependentSheets = orderedNames.filter((n) => dependentSet.has(n));

  return {
    effectivePacketType: options.packetType,
    effectiveCategory,
    effectiveProviderIsBusiness,
    defaultSelectedSheets,
    allSelectedSheets,
    providerSheets,
    dependentSheets,
    checklist,
  };
}

/**
 * Toggles a single sheet ON or OFF inside a packet type's custom override relative to default rules.
 */
export function toggleSheetInPacketOverride(
  prevOverrides: PacketOverridesByType,
  packetType: AccountPacketType,
  sheetName: string,
  defaultSelected: Set<string>,
  shouldInclude: boolean
): PacketOverridesByType {
  const cur = prevOverrides[packetType] || { includeSheets: [], excludeSheets: [] };
  const includeSet = new Set(cur.includeSheets);
  const excludeSet = new Set(cur.excludeSheets);
  const isDefault = defaultSelected.has(sheetName);

  if (shouldInclude) {
    excludeSet.delete(sheetName);
    if (!isDefault) includeSet.add(sheetName);
    else includeSet.delete(sheetName);
  } else {
    includeSet.delete(sheetName);
    if (isDefault) excludeSet.add(sheetName);
    else excludeSet.delete(sheetName);
  }

  const nextOverride: PacketTypeCustomOverride = {
    includeSheets: [...includeSet],
    excludeSheets: [...excludeSet],
  };

  if (nextOverride.includeSheets.length === 0 && nextOverride.excludeSheets.length === 0) {
    const copy = { ...prevOverrides };
    delete copy[packetType];
    return copy;
  }

  return {
    ...prevOverrides,
    [packetType]: nextOverride,
  };
}

/**
 * Saves the user's current manual sheet checkboxes as the custom include/exclude override for a packet type.
 */
export function snapshotTicksToPacketOverride(
  prevOverrides: PacketOverridesByType,
  packetType: AccountPacketType,
  allFormSheetNames: string[],
  defaultSelected: Set<string>,
  currentSelected: Set<string>
): PacketOverridesByType {
  const includeSheets: string[] = [];
  const excludeSheets: string[] = [];
  for (const name of allFormSheetNames) {
    const isDef = defaultSelected.has(name);
    const isCur = currentSelected.has(name);
    if (isCur && !isDef) includeSheets.push(name);
    if (!isCur && isDef) excludeSheets.push(name);
  }
  if (includeSheets.length === 0 && excludeSheets.length === 0) {
    const copy = { ...prevOverrides };
    delete copy[packetType];
    return copy;
  }
  return {
    ...prevOverrides,
    [packetType]: { includeSheets, excludeSheets },
  };
}
