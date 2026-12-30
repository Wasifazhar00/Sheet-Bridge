import { DEFAULT_TEMPLATES } from "../data/templates";
import type { MasterRow, PortableBackup, RawTextLogEntry, SheetTemplate } from "../types";
import { computeBackupChecksum, verifyBackupChecksum } from "./integrity";

const KEYS = {
  templates: "sheetbridge_templates_v1",
  rows: "sheetbridge_rows_v1",
  rawLogs: "sheetbridge_rawlogs_v1",
  activeTemplateId: "sheetbridge_active_tpl_v1",
  autoAppend: "sheetbridge_auto_append_v1",
} as const;

const ENTITY_BARE_ANCHOR_RE =
  /^(name|full\s*name|cnic|nic|snic|id|address|adress|addr|present\s*address|current\s*address|country|relationship|relation|rishta|father\s*name|husband\s*name|mobile|phone|cell|contact|mobile\s*no|phone\s*no|branch|city|date)$/i;

export function migrateTemplates(list: SheetTemplate[]): SheetTemplate[] {
  const merged = list.map((t: SheetTemplate) => {
    if (t.id !== "tpl-bank-aof") return t;
    let nextTpl = /nbp|bank account form/i.test(t.name)
      ? {
          ...t,
          name: "Standard Form (Multi-Column)",
          description:
            "Extracts profile, ID, contact, employment, account, emergency contact, and reference fields from multi-column forms.",
        }
      : t;
    const defaultAof = DEFAULT_TEMPLATES.find((d) => d.id === "tpl-bank-aof");
    if (Array.isArray(nextTpl.fields) && defaultAof) {
      let nextFields = [...nextTpl.fields];
      const hasCustName = nextFields.some((f) => f.key === "name_as_per_cnic");
      if (!hasCustName) {
        const custRule = defaultAof.fields.find((f) => f.key === "name_as_per_cnic");
        if (custRule) {
          const rebuilt = [];
          for (const f of nextFields) {
            if (f.key === "title_of_account") {
              rebuilt.push({
                ...f,
                label: "Title of Account",
                anchors: f.anchors.filter((a) => a.toLowerCase() !== "name as per cnic"),
              });
              rebuilt.push(custRule);
            } else {
              rebuilt.push(f);
            }
          }
          nextFields = rebuilt;
        }
      }
      // Normalize legacy next_of_kin_relationship -> next_of_kin_relation and clean ambiguous bare anchors
      nextFields = nextFields.map((f) => {
        const normalizedKey = f.key === "next_of_kin_relationship" ? "next_of_kin_relation" : f.key;
        if (normalizedKey === "opening_date") {
          const cleanedAnchors = f.anchors.filter((a) => a.trim().toLowerCase() !== "date");
          return {
            ...f,
            key: normalizedKey,
            anchors: cleanedAnchors.length > 0 ? cleanedAnchors : ["account opening date", "opening date", "date of opening"],
          };
        }
        if (normalizedKey === "branch") {
          return {
            ...f,
            key: normalizedKey,
            anchors: f.anchors.filter((a) => !/\b(code|name|cd)\b/i.test(a)),
          };
        }
        if (/^(remitter_|remittance_|funds_provider_|funds_from$|alternate_mobile_no$|residence_phone$|office_phone$|country_of_birth$|country_of_residence$|present_department$|employee_no$|public_servant_bs_grade$)/.test(normalizedKey)) {
          const defaultMatch = defaultAof.fields.find((df) => df.key === normalizedKey);
          const cleaned = f.anchors.filter((a) => !ENTITY_BARE_ANCHOR_RE.test(a.trim()));
          const mergedAnchors = Array.from(
            new Set([...(cleaned.length > 0 ? cleaned : []), ...(defaultMatch?.anchors ?? f.anchors)])
          );
          return {
            ...f,
            key: normalizedKey,
            sectionHint: f.sectionHint || defaultMatch?.sectionHint,
            anchors: mergedAnchors,
          };
        }
        const defaultMatch = defaultAof.fields.find((df) => df.key === normalizedKey);
        if (defaultMatch && (normalizedKey === "employer_name" || normalizedKey === "present_city" || normalizedKey === "mobile_no" || normalizedKey === "monthly_income" || normalizedKey === "department" || normalizedKey === "account_type" || normalizedKey === "source_of_income")) {
          return {
            ...f,
            key: normalizedKey,
            anchors: Array.from(new Set([...f.anchors, ...defaultMatch.anchors])),
          };
        }
        return normalizedKey !== f.key ? { ...f, key: normalizedKey } : f;
      });
      // Inject business_address if absent
      if (!nextFields.some((f) => f.key === "business_address" || f.key === "employer_address")) {
        const bizAddrRule = defaultAof.fields.find((f) => f.key === "business_address");
        if (bizAddrRule) {
          const empIdx = nextFields.findIndex((f) => f.key === "employer_name");
          if (empIdx >= 0) nextFields.splice(empIdx + 1, 0, bizAddrRule);
          else nextFields.push(bizAddrRule);
        }
      }
      // Inject branch_code & branch_name right before branch if absent
      const hasBranchCode = nextFields.some((f) => f.key === "branch_code");
      const hasBranchName = nextFields.some((f) => f.key === "branch_name");
      if (!hasBranchCode || !hasBranchName) {
        const codeRule = defaultAof.fields.find((f) => f.key === "branch_code");
        const nameRule = defaultAof.fields.find((f) => f.key === "branch_name");
        const brIdx = nextFields.findIndex((f) => f.key === "branch");
        const toInsert = [
          ...(!hasBranchCode && codeRule ? [codeRule] : []),
          ...(!hasBranchName && nameRule ? [nameRule] : []),
        ];
        if (toInsert.length > 0) {
          if (brIdx >= 0) nextFields.splice(brIdx, 0, ...toInsert);
          else nextFields.push(...toInsert);
        }
      }
      // Ensure every new built-in AOF field (phones, mandate, NOK relation/contact, remitter_*, funds_provider_*) exists
      const presentKeys = new Set(nextFields.map((f) => f.key));
      for (let dIdx = 0; dIdx < defaultAof.fields.length; dIdx++) {
        const df = defaultAof.fields[dIdx];
        if (presentKeys.has(df.key)) continue;
        const prevDefaultKey = dIdx > 0 ? defaultAof.fields[dIdx - 1].key : "";
        const anchorIdx = prevDefaultKey ? nextFields.findIndex((f) => f.key === prevDefaultKey) : -1;
        if (anchorIdx >= 0) {
          nextFields.splice(anchorIdx + 1, 0, df);
        } else {
          nextFields.push(df);
        }
        presentKeys.add(df.key);
      }
      nextTpl = { ...nextTpl, fields: nextFields };
    }
    return nextTpl;
  });

  const retiredIds = new Set(["tpl-invoice", "tpl-po", "tpl-shipping", "tpl-hr"]);
  const seenIds = new Set<string>();
  const seenNames = new Set<string>();
  const deduped: SheetTemplate[] = [];
  for (const t of merged) {
    const idKey = String(t.id || "");
    if (retiredIds.has(idKey) && !t.isCustom) continue;
    const nameKey = `${String(t.name || "").trim().toLowerCase()}::${Array.isArray(t.fields) ? t.fields.length : 0}`;
    if (!idKey || seenIds.has(idKey) || seenNames.has(nameKey)) continue;
    seenIds.add(idKey);
    seenNames.add(nameKey);
    deduped.push(t);
  }
  for (const builtInId of ["tpl-bilingual", "tpl-bank-aof"]) {
    if (!deduped.some((t: SheetTemplate) => t.id === builtInId)) {
      const tpl = DEFAULT_TEMPLATES.find((t) => t.id === builtInId);
      if (tpl) deduped.unshift(tpl);
    }
  }
  return deduped;
}

export function loadTemplates(): SheetTemplate[] {
  try {
    const raw = localStorage.getItem(KEYS.templates);
    if (!raw) return DEFAULT_TEMPLATES;
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed) && parsed.length > 0) {
      return migrateTemplates(parsed);
    }
    return DEFAULT_TEMPLATES;
  } catch {
    return DEFAULT_TEMPLATES;
  }
}

export function saveTemplates(templates: SheetTemplate[]): void {
  try {
    localStorage.setItem(KEYS.templates, JSON.stringify(templates));
  } catch {
    // Ignore quota errors gracefully
  }
}

export function loadRows(): MasterRow[] {
  // Always start with a clean workspace without lingering customer data from past sessions
  try {
    localStorage.removeItem(KEYS.rows);
  } catch {
    // Ignore storage errors
  }
  return [];
}

export function saveRows(_rows: MasterRow[]): void {
  // Keep extracted customer rows strictly in memory for privacy (never persist PII to disk/localStorage)
  try {
    localStorage.removeItem(KEYS.rows);
  } catch {
    // Ignore storage errors gracefully
  }
}

export function loadRawLogs(): RawTextLogEntry[] {
  // Always start with clean logs without lingering customer data from past sessions
  try {
    localStorage.removeItem(KEYS.rawLogs);
  } catch {
    // Ignore storage errors
  }
  return [];
}

export function saveRawLogs(_logs: RawTextLogEntry[]): void {
  // Keep raw PDF text logs strictly in memory for privacy (never persist PII to disk/localStorage)
  try {
    localStorage.removeItem(KEYS.rawLogs);
  } catch {
    // Ignore storage errors gracefully
  }
}

export function loadActiveTemplateId(fallbackId: string): string {
  try {
    return localStorage.getItem(KEYS.activeTemplateId) || fallbackId;
  } catch {
    return fallbackId;
  }
}

export function saveActiveTemplateId(id: string): void {
  try {
    localStorage.setItem(KEYS.activeTemplateId, id);
  } catch {
    // Ignore
  }
}

export function loadAutoAppend(): boolean {
  try {
    const raw = localStorage.getItem(KEYS.autoAppend);
    // Default off so users can review/teach/compare with existing sheet before saving
    return raw === null ? false : raw === "true";
  } catch {
    return false;
  }
}

export function saveAutoAppend(enabled: boolean): void {
  try {
    localStorage.setItem(KEYS.autoAppend, String(enabled));
  } catch {
    // Ignore
  }
}

export async function exportPortableBackup(
  payload: Omit<PortableBackup, "app" | "version" | "exportedAt" | "checksum">
): Promise<string> {
  const base: Omit<PortableBackup, "checksum"> = {
    app: "SheetBridge",
    version: 3,
    exportedAt: new Date().toISOString(),
    ...payload,
  };
  const checksum = await computeBackupChecksum(base);
  const backup: PortableBackup = { ...base, checksum };
  const blob = new Blob([JSON.stringify(backup, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  const now = new Date();
  const stamp = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
  a.download = `SheetBridge_Backup_${stamp}.json`;
  a.style.display = "none";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 15000);
  return checksum;
}

export async function parseAndVerifyPortableBackup(
  jsonText: string
): Promise<{ backup: PortableBackup; integrityNote: string }> {
  const data = JSON.parse(jsonText) as Partial<PortableBackup>;
  if (data.app !== "SheetBridge" || !Array.isArray(data.templates) || !Array.isArray(data.rows)) {
    throw new Error("This file is not a valid SheetBridge portable backup (.json).");
  }
  const normalized: PortableBackup = {
    app: "SheetBridge",
    version: data.version === 3 ? 3 : 2,
    exportedAt: data.exportedAt || new Date().toISOString(),
    checksum: data.checksum,
    templates: data.templates,
    rows: data.rows,
    rawLogs: Array.isArray(data.rawLogs) ? data.rawLogs : [],
    learnedRules: Array.isArray(data.learnedRules) ? data.learnedRules : [],
    activityLog: Array.isArray(data.activityLog) ? data.activityLog : [],
    activeTemplateId:
      typeof data.activeTemplateId === "string" &&
      data.templates.some((t) => t.id === data.activeTemplateId)
        ? data.activeTemplateId
        : data.templates[0]?.id || DEFAULT_TEMPLATES[0].id,
    customSynonyms: Array.isArray(data.customSynonyms) ? data.customSynonyms : undefined,
    aiToolsConfig:
      data.aiToolsConfig && typeof data.aiToolsConfig === "object"
        ? data.aiToolsConfig
        : undefined,
  };

  const check = await verifyBackupChecksum(normalized);
  if (!check.valid) {
    throw new Error(check.reason || "Backup checksum verification failed.");
  }
  return {
    backup: normalized,
    integrityNote: normalized.checksum
      ? `SHA-256 verified (${normalized.checksum.slice(0, 10)}...)`
      : "Legacy backup loaded (no checksum present)",
  };
}

