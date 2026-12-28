import type {
  CustomSynonymEntry,
  ExtractedFieldValue,
  FieldRule,
  FieldType,
  SheetTemplate,
  WorkbookProfile,
} from "../types";
import { classifyValueEntity, explainFieldToLabel, normalizeBasic } from "./semanticBrain";
import {
  isAccountTitleLabel,
  isOpeningDateLabel,
  isPresentAddressLine1Label,
  isPresentAddressLine2Label,
} from "./validation";
import { applyAntiSwapPenalty } from "./workbookAnalyzer";

export function slugifyExcelHeader(header: string): string {
  const clean = normalizeBasic(header)
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_+|_+$/g, "");
  return clean ? `excel_${clean}` : "excel_col";
}

function inferFieldTypeFromExcel(header: string, samples: string[]): FieldType {
  const h = normalizeBasic(header);
  if (/\b(date|dob|pob|expiry|issue|valid|opening|dt)\b/.test(h)) return "date";
  if (/\b(email|e mail|mail)\b/.test(h)) return "email";
  if (/\b(mobile|mob|phone|cell|tel|contact)\b/.test(h)) return "phone";
  if (/\b(income|salary|sal|amount|limit|debit|credit|balance|turnover|fee)\b/.test(h)) {
    return "currency";
  }

  for (const sample of samples) {
    const entity = classifyValueEntity(sample);
    if (entity === "date") return "date";
    if (entity === "email") return "email";
    if (entity === "mobile") return "phone";
    if (entity === "amount") return "currency";
  }

  return "text";
}

/**
 * Returns the set of field keys required by the active Excel Master Data sheet
 * (all non-formula columns/rows mapped to a field, scoped to the selected Account Type's
 * forms when formula links or form slots identify form-specific requirements).
 */
export function getActiveExcelMappedKeys(
  workbook: WorkbookProfile | null,
  activeFormSheetNames?: Set<string> | null
): Set<string> {
  const keys = new Set<string>();
  if (!workbook) return keys;
  const masterSheet =
    workbook.sheets.find((s) => s.name === workbook.masterSheetName) || workbook.sheets[0];
  if (!masterSheet) return keys;

  const hasFormLinks = masterSheet.columns.some((c) => (c.referencedByForms?.length ?? 0) > 0);
  const useScopedForms = Boolean(activeFormSheetNames && activeFormSheetNames.size > 0);

  if (useScopedForms && hasFormLinks && activeFormSheetNames) {
    // 1) Master rows/columns directly referenced by formulas in the selected Account Type's forms,
    //    plus standalone Master Data columns that aren't exclusively tied to another form sheet
    //    (e.g. CIF No, CNIC Issue/Expiry Date, DOB, Permanent/Business Address).
    for (const col of masterSheet.columns) {
      if (col.isFormulaColumn || !col.mappedFieldKey) continue;
      const refs = col.referencedByForms ?? [];
      if (refs.length === 0 || refs.some((formName) => activeFormSheetNames.has(formName))) {
        keys.add(col.mappedFieldKey);
      }
    }
    // 2) Form slots (direct labels) on the selected Account Type's forms
    for (const sheet of workbook.sheets) {
      if (!activeFormSheetNames.has(sheet.name)) continue;
      for (const slot of sheet.formSlots) {
        if (slot.suggestedFieldKey) keys.add(slot.suggestedFieldKey);
      }
    }
    // If scoped lookup found requirements, return them (fallback to all Master columns if none matched)
    if (keys.size > 0) return keys;
  }

  for (const col of masterSheet.columns) {
    if (!col.isFormulaColumn && col.mappedFieldKey) {
      keys.add(col.mappedFieldKey);
    }
  }
  if (useScopedForms && activeFormSheetNames) {
    for (const sheet of workbook.sheets) {
      if (!activeFormSheetNames.has(sheet.name)) continue;
      for (const slot of sheet.formSlots) {
        if (slot.suggestedFieldKey) keys.add(slot.suggestedFieldKey);
      }
    }
  }
  return keys;
}

/**
 * Computes the default selected field keys after PDF extraction:
 * - When an Excel workbook is active AND `excelOnly` is enabled: selects ONLY fields
 *   required by the active Excel Master Data sheet (and active Account Type forms when selected)
 *   that have a non-empty value in the PDF. Other extracted fields stay unchecked for manual opt-in.
 * - Otherwise selects all non-empty extracted fields.
 */
export function computeAutoSelectedFieldKeys(
  fields: ExtractedFieldValue[],
  workbook: WorkbookProfile | null,
  excelOnly = true,
  activeFormSheetNames?: Set<string> | null,
  packetType?: string
): Set<string> {
  const isAllowedForPacket = (key: string): boolean => {
    if (packetType && packetType !== "remittance" && /^(remitter_|remittance_)/.test(key)) {
      return false;
    }
    if (packetType && packetType !== "joint-minor-eos" && /^(funds_provider_|funds_from$)/.test(key)) {
      return false;
    }
    return true;
  };
  const excelKeys = excelOnly ? getActiveExcelMappedKeys(workbook, activeFormSheetNames) : new Set<string>();
  if (excelOnly && excelKeys.size > 0) {
    return new Set(
      fields
        .filter((f) => f.value.trim() !== "" && excelKeys.has(f.key) && isAllowedForPacket(f.key))
        .map((f) => f.key)
    );
  }
  return new Set(
    fields
      .filter((f) => f.value.trim() !== "" && isAllowedForPacket(f.key))
      .map((f) => f.key)
  );
}

/**
 * Synchronizes all non-formula columns of the active Excel Master Sheet
 * into an effective extraction template (without mutating saved base templates)
 * so every active Excel requirement is automatically searched in dropped PDFs.
 */
export function buildExcelAwareTemplate(
  baseTemplate: SheetTemplate,
  workbook: WorkbookProfile | null,
  customSynonyms: CustomSynonymEntry[] = []
): {
  effectiveTemplate: SheetTemplate;
  syncedWorkbook: WorkbookProfile | null;
  dynamicFieldCount: number;
} {
  if (!workbook) {
    return {
      effectiveTemplate: baseTemplate,
      syncedWorkbook: null,
      dynamicFieldCount: 0,
    };
  }

  const masterSheet =
    workbook.sheets.find((s) => s.name === workbook.masterSheetName) || workbook.sheets[0];
  if (!masterSheet) {
    return {
      effectiveTemplate: baseTemplate,
      syncedWorkbook: workbook,
      dynamicFieldCount: 0,
    };
  }

  const nextFields: FieldRule[] = baseTemplate.fields.map((f) => ({ ...f }));
  const fieldByKey = new Map(nextFields.map((f) => [f.key, f]));
  const usedDynamicKeys = new Set<string>(nextFields.map((f) => f.key));
  let dynamicFieldCount = 0;
  let wbChanged = false;

  const healSpecialExcelColumnKey = (header: string, existingKey?: string): string | undefined => {
    const low = header.replace(/[\s\u00A0]+/g, " ").trim().toLowerCase();
    if (!low) return existingKey;
    if (isPresentAddressLine1Label(header)) {
      return "present_address_1";
    }
    if (isPresentAddressLine2Label(header)) {
      return "present_address_2";
    }
    if (/\b(branch|br\.?)\s*(code|cd|no\.?|number|#)\b|\bbr\.?\s*cd\b/i.test(low) && !/\b(name|address|adress|iban|swift|bic|title|opening\s*date)\b/i.test(low)) {
      return "branch_code";
    }
    if (/\b(branch|br\.?)\s*name\b|\bname\s+of\s+(the\s+)?branch\b|\bopening\s+branch\b/i.test(low) && !/\b(code|cd|address|adress|iban|swift|bic|opening\s*date|officer|manager)\b/i.test(low)) {
      return "branch_name";
    }
    if (isOpeningDateLabel(header)) {
      return "opening_date";
    }
    if (isAccountTitleLabel(header)) {
      return "title_of_account";
    }
    return existingKey;
  };

  const ensureSpecialField = (specialKey: string, defaultLabel: string, anchors: string[]) => {
    if (fieldByKey.has(specialKey)) return fieldByKey.get(specialKey)!;
    const rule: FieldRule = {
      id: `excel-special-${specialKey}`,
      key: specialKey,
      label: defaultLabel,
      type: "text",
      required: false,
      anchors,
      regex: "",
      isExcelDynamic: true,
      excelHeader: defaultLabel,
    };
    const presentIdx = nextFields.findIndex((f) => f.key === "present_address");
    if (presentIdx >= 0) {
      nextFields.splice(presentIdx + 1, 0, rule);
    } else {
      nextFields.push(rule);
    }
    fieldByKey.set(specialKey, rule);
    usedDynamicKeys.add(specialKey);
    return rule;
  };

  const updatedColumns = masterSheet.columns.map((col) => {
    if (col.isFormulaColumn) return col;
    const tracedLabels = (col.tracedFormLabels ?? []).filter(Boolean);
    const mergeAnchors = (anchors: string[]) => {
      const seen = new Set<string>();
      const out: string[] = [];
      for (const a of [col.header, ...tracedLabels, ...anchors]) {
        const clean = a.trim();
        const key = normalizeBasic(clean);
        if (!clean || !key || seen.has(key)) continue;
        seen.add(key);
        out.push(clean);
      }
      return out;
    };

    const healedKey = healSpecialExcelColumnKey(col.header, col.mappedFieldKey);
    if (healedKey === "present_address_1") {
      const rule = ensureSpecialField("present_address_1", col.header || "Address Line 1", [
        col.header || "Address Line 1",
        "Address Line 1",
        "Present Address Line 1",
      ]);
      rule.excelHeader = col.header;
      rule.anchors = mergeAnchors(rule.anchors);
      if (col.mappedFieldKey !== "present_address_1") {
        wbChanged = true;
        return { ...col, mappedFieldKey: "present_address_1", confidence: 99 };
      }
      return col;
    }
    if (healedKey === "present_address_2") {
      const rule = ensureSpecialField("present_address_2", col.header || "Address Line 2", [
        col.header || "Address Line 2",
        "Address Line 2",
        "Present Address Line 2",
      ]);
      rule.excelHeader = col.header;
      rule.anchors = mergeAnchors(rule.anchors);
      if (col.mappedFieldKey !== "present_address_2") {
        wbChanged = true;
        return { ...col, mappedFieldKey: "present_address_2", confidence: 99 };
      }
      return col;
    }

    // 1. Check if column maps (or healed) to an existing built-in field
    const targetBuiltInKey = healedKey || col.mappedFieldKey;
    if (targetBuiltInKey && fieldByKey.has(targetBuiltInKey)) {
      const existingField = fieldByKey.get(targetBuiltInKey)!;
      if (!existingField.excelHeader) {
        existingField.excelHeader = col.header;
      }
      existingField.anchors = mergeAnchors(existingField.anchors);
      if (targetBuiltInKey !== col.mappedFieldKey) {
        wbChanged = true;
        return { ...col, mappedFieldKey: targetBuiltInKey, confidence: Math.max(col.confidence || 0, 98) };
      }
      return col;
    }

    // 2. Try semantic match strictly against built-in template fields (never merge two distinct Master Data columns together!)
    let bestField: FieldRule | null = null;
    let bestScore = 0;
    const builtInFields = nextFields.filter((f) => !f.isExcelDynamic);
    for (const f of builtInFields) {
      const sem = explainFieldToLabel(
        f.key,
        f.label,
        f.anchors,
        col.header,
        customSynonyms,
        "balanced"
      );
      const safeScore = applyAntiSwapPenalty(col.header, f.key, sem.score);
      if (safeScore > bestScore) {
        bestScore = safeScore;
        bestField = f;
      }
    }
    if (!bestField || bestScore < 84) {
      for (const tracedLabel of tracedLabels) {
        for (const f of builtInFields) {
          const sem = explainFieldToLabel(
            f.key,
            f.label,
            f.anchors,
            tracedLabel,
            customSynonyms,
            "balanced"
          );
          const safeScore = applyAntiSwapPenalty(col.header, f.key, sem.score);
          if (safeScore >= 92 && safeScore > bestScore) {
            bestScore = safeScore;
            bestField = f;
          }
        }
      }
    }

    if (bestField && bestScore >= 84) {
      if (!bestField.excelHeader) bestField.excelHeader = col.header;
      bestField.anchors = mergeAnchors(bestField.anchors);
      wbChanged = true;
      return {
        ...col,
        mappedFieldKey: bestField.key,
        confidence: Math.min(99, bestScore),
      };
    }

    // 3. No built-in template column matched -> auto-synthesize live Excel requirement!
    let dynKey = slugifyExcelHeader(col.header);
    if (usedDynamicKeys.has(dynKey)) {
      dynKey = col.rowNumber ? `${dynKey}_r${col.rowNumber}` : `${dynKey}_${col.letter.toLowerCase()}`;
    }
    usedDynamicKeys.add(dynKey);
    dynamicFieldCount += 1;

    const dynSynonyms = customSynonyms
      .filter((s) => s.targetKey === dynKey)
      .map((s) => s.phrase);

    const dynRule: FieldRule = {
      id: `excel-col-${col.letter.toLowerCase()}-${dynKey}`,
      key: dynKey,
      label: col.header,
      type: inferFieldTypeFromExcel(col.header, col.sampleValues),
      required: false,
      anchors: mergeAnchors(dynSynonyms),
      regex: "",
      isExcelDynamic: true,
      excelHeader: col.header,
    };

    nextFields.push(dynRule);
    fieldByKey.set(dynKey, dynRule);
    wbChanged = true;

    return {
      ...col,
      mappedFieldKey: dynKey,
      confidence: 100,
    };
  });

  const syncedWorkbook: WorkbookProfile = wbChanged
    ? {
        ...workbook,
        sheets: workbook.sheets.map((s) =>
          s.name === masterSheet.name ? { ...s, columns: updatedColumns } : s
        ),
      }
    : workbook;

  return {
    effectiveTemplate: {
      ...baseTemplate,
      fields: nextFields,
    },
    syncedWorkbook,
    dynamicFieldCount,
  };
}
