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
import {
  compareExcelAndPdfValues,
  isFieldRequiredForAccountType,
} from "./valueComparison";
import { applyAntiSwapPenalty } from "./workbookAnalyzer";
import type { ExcelDataCellSnapshot } from "./workbookSurgicalFill";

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
  packetType?: string,
  excelSnapshots?: ExcelDataCellSnapshot[] | Record<string, ExcelDataCellSnapshot>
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

  const hasRemittanceDataInPdf = fields.some(
    (f) => /^(remitter_|remittance_)/.test(f.key) && f.value.trim() !== ""
  );
  const hasFundsProviderDataInPdf = fields.some(
    (f) => /^(funds_provider_|funds_from$)/.test(f.key) && f.value.trim() !== ""
  );

  const snapByKey = new Map<string, ExcelDataCellSnapshot>();
  if (Array.isArray(excelSnapshots)) {
    for (const s of excelSnapshots) {
      if (!snapByKey.has(s.fieldKey) || (!snapByKey.get(s.fieldKey)!.value && s.value)) {
        snapByKey.set(s.fieldKey, s);
      }
    }
  } else if (excelSnapshots) {
    for (const [k, s] of Object.entries(excelSnapshots)) {
      snapByKey.set(k, s);
    }
  }

  const excelKeys = excelOnly ? getActiveExcelMappedKeys(workbook, activeFormSheetNames) : new Set<string>();
  const shouldIncludeField = (f: ExtractedFieldValue): boolean => {
    const pdfVal = f.value.trim();
    if (!pdfVal) return false;
    if (!isAllowedForPacket(f.key)) return false;
    if (excelOnly && excelKeys.size > 0 && !excelKeys.has(f.key)) return false;

    const snap = snapByKey.get(f.key);
    const label = snap?.header || f.label;
    if (
      packetType &&
      !isFieldRequiredForAccountType(f.key, label, packetType, {
        hasRemittanceDataInPdf,
        hasFundsProviderDataInPdf,
        excelValue: snap?.value,
      })
    ) {
      return false;
    }

    if (snap) {
      const cmp = compareExcelAndPdfValues(f.key, snap.header, snap.value, pdfVal);
      if (cmp.isEquivalent) {
        return false;
      }
    }
    return true;
  };

  return new Set(fields.filter(shouldIncludeField).map((f) => f.key));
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

    // Branch Details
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

    // Funds Provider Info block headers
    if (/\b(cnic|nic|id)\s*of\s*funds?\s*provider\b|\bfunds?\s*provider\s*cnic\b/i.test(low)) {
      return "funds_provider_cnic";
    }
    if (/\bname\s*of\s*funds?\s*provider\b|\bfunds?\s*provider\s*name\b/i.test(low)) {
      return "funds_provider_name";
    }
    if (/\bfather\s*name\s*of\s*funds?\s*provider\b|\bfunds?\s*provider\s*father\b/i.test(low)) {
      return "funds_provider_father_name";
    }
    if (/\bad[d]?ress\s*of\s*funds?\s*provider\b|\bfunds?\s*provider\s*ad[d]?ress\b/i.test(low)) {
      return "funds_provider_address";
    }
    if (/\bin\s+capacity\s+of\b/i.test(low)) {
      return "funds_provider_capacity";
    }
    if (/\bfunds?\s+from\b/i.test(low)) {
      return "funds_from";
    }
    if (low === "relation" || low === "relationship") {
      return "funds_provider_relation";
    }

    // Customer Personal & Business Details
    if (/^account\s+holder\s+name$/i.test(low) || /^customer\s+name$/i.test(low)) {
      return "name_as_per_cnic";
    }
    if (/^account\s+number$/i.test(low)) {
      return "account_number";
    }
    if (/^name\s+of\s+customer['’s]*\s*business$/i.test(low) || /^business\s+name$/i.test(low)) {
      return "employer_name";
    }
    if (/^nature\s+of\s+customer['’s]*\s*business$/i.test(low) || /^nature\s+of\s+business$/i.test(low)) {
      return "occupation";
    }
    if (/^business\s+ad[d]?ress$/i.test(low)) {
      return "business_address";
    }
    if (/^source\s+of\s+(fund|funds|income)$/i.test(low)) {
      return "source_of_income";
    }
    if (/^father\s+name$/i.test(low)) {
      return "father_husband_name";
    }
    if (/^cnic$/i.test(low) || /^identity\s+no\.?$/i.test(low)) {
      return "identity_no";
    }

    // Additional AOF / KYC Details (Column G)
    if (/\bcif\s*(number|no\.?|num)?\b/i.test(low)) {
      return "cif_no";
    }
    if (/^date\s+of\s+birth$/i.test(low) || /^dob$/i.test(low)) {
      return "date_of_birth";
    }
    if (/^country\s+of\s+birth$/i.test(low)) {
      return "country_of_birth";
    }
    if (/^city\s*\/\s*state$/i.test(low) || /^present\s+city$/i.test(low)) {
      return "present_city";
    }
    if (/^country\s+of\s+residence$/i.test(low)) {
      return "country_of_residence";
    }
    if (/^contact\s+no\.?\s*\(?pakistan\)?$/i.test(low) || /^mobile\s*no\.?$/i.test(low)) {
      return "mobile_no";
    }
    if (/^contact\s+no\.?\s*\(?other\)?$/i.test(low) || /^other\s+phone$/i.test(low)) {
      return "alternate_mobile_no";
    }
    if (/^profession\s*\/\s*occupation$/i.test(low)) {
      return "occupation";
    }
    if (
      /^(?:expected|estimated|projected|anticipated)?\s*monthly\s+turnover(?:\s*\(pkr\)|\s*amount)?$/i.test(low) ||
      /^expected\s+turnover(?:\s*\(pkr\))?$/i.test(low) ||
      /^monthly\s+income$/i.test(low)
    ) {
      return "monthly_income";
    }
    if (/^public\s+servant\s+bs\s+grade$/i.test(low)) {
      return "public_servant_bs_grade";
    }
    if (/^cmc\s*\/\s*employee\s+no\.?$/i.test(low)) {
      return "employee_no";
    }
    if (/^parent\s+department$/i.test(low)) {
      return "department";
    }
    if (/^present\s+dept\s*\/\s*posting$/i.test(low) || /^present\s+department$/i.test(low)) {
      return "present_department";
    }
    if (/^account\s+type\s*\/\s*product\s*choos?en$/i.test(low) || /^product\s*choos?en$/i.test(low)) {
      return "account_type";
    }
    if (/^mandate\s+of\s+account$/i.test(low)) {
      return "mandate_of_account";
    }
    if (/^email\s+ad[d]?ress$/i.test(low)) {
      return "email_address";
    }
    if (/^cnic\s+issue\s+date$/i.test(low) || /^issue\s+date$/i.test(low)) {
      return "cnic_issue_date";
    }
    if (/^cnic\s+expiry\s+date$/i.test(low) || /^expiry\s+date$/i.test(low)) {
      return "cnic_expiry_date";
    }
    if (/^iban(?:\s*(?:no\.?|number))?$/i.test(low)) {
      return "iban";
    }
    if (/^(?:residence|res\.?|home|landline|ptcl)\s*(?:phone|tel|no\.?)?$/i.test(low)) {
      return "residence_phone";
    }
    if (/^(?:office|off\.?|work)\s*(?:phone|tel)\s*(?:no\.?)?$/i.test(low)) {
      return "office_phone";
    }
    if (/^(?:pep|pep\s*exposed|politically\s*exposed(?:\s*person)?)$/i.test(low)) {
      return "pep_exposed";
    }
    if (/^name\s+on\s+(?:debit\s+)?card$/i.test(low)) {
      return "name_on_debit_card";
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
    const isBareAmbiguousLabel = (lbl: string): boolean =>
      /^(cnic|snic|nic|id|id\s*no|id\s*number|name|full\s*name|name\s*as\s*per\s*cnic|customer\s*name|father\s*name|father\s*husband\s*name|husband\s*name|address|adress|addr|present\s*address|current\s*address|country|relationship|relation|rishta|mobile|phone|cell|contact|mobile\s*no|phone\s*no|branch|city|date|source\s*of\s*income|source\s*of\s*funds?)$/i.test(
        lbl.replace(/[:：=\s]+$/g, "").trim()
      );
    const isScopedOrDisambiguatedKey = (fk: string): boolean =>
      /^(remitter_|remittance_|funds_provider_|funds_from$|next_of_kin_|alternate_mobile_no$|residence_phone$|office_phone$|title_of_account$|name_as_per_cnic$|business_address$|employer_address$|employer_name$|present_city$|country_of_birth$|country_of_residence$|present_department$|employee_no$|public_servant_bs_grade$|present_address_1$|present_address_2$|branch_code$|branch_name$|opening_date$|mandate_of_account$)/.test(
        fk
      );

    const mergeAnchors = (anchors: string[], targetKey?: string) => {
      const seen = new Set<string>();
      const out: string[] = [];
      const protectFromBare = Boolean(targetKey && isScopedOrDisambiguatedKey(targetKey));
      const candidatePool = [col.header, ...tracedLabels].filter(
        (lbl) => !protectFromBare || !isBareAmbiguousLabel(lbl)
      );
      for (const a of [...candidatePool, ...anchors]) {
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
      rule.anchors = mergeAnchors(rule.anchors, "present_address_1");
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
      rule.anchors = mergeAnchors(rule.anchors, "present_address_2");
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
      existingField.anchors = mergeAnchors(existingField.anchors, targetBuiltInKey);
      if (targetBuiltInKey !== col.mappedFieldKey) {
        wbChanged = true;
        return { ...col, mappedFieldKey: targetBuiltInKey, confidence: Math.max(col.confidence || 0, 98) };
      }
      return col;
    }

    // 2. Try semantic match strictly against built-in template fields (never merge two distinct Master Data columns together!)
    const roleLockedSecondary =
      col.expectedEntityRole === "remitter" ||
      col.expectedEntityRole === "funds-provider" ||
      col.section === "Remittance Info" ||
      col.section === "Funds Provider Info";
    let bestField: FieldRule | null = null;
    let bestScore = 0;
    const builtInFields = nextFields.filter((f) => {
      if (f.isExcelDynamic) return false;
      if (roleLockedSecondary) {
        if (col.expectedEntityRole === "remitter" || col.section === "Remittance Info") {
          return /^(remitter_|remittance_)/.test(f.key);
        }
        return /^(funds_provider_|funds_from$)/.test(f.key);
      }
      return true;
    });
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
    if ((!bestField || bestScore < 84) && !roleLockedSecondary) {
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
      bestField.anchors = mergeAnchors(bestField.anchors, bestField.key);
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
