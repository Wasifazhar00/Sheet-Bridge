import type {
  CustomSynonymEntry,
  FieldRule,
  FieldType,
  SheetTemplate,
  WorkbookProfile,
} from "../types";
import { classifyValueEntity, explainFieldToLabel, normalizeBasic } from "./semanticBrain";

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

  const updatedColumns = masterSheet.columns.map((col) => {
    if (col.isFormulaColumn) return col;

    // 1. Check if column already maps to an existing built-in field
    if (col.mappedFieldKey && fieldByKey.has(col.mappedFieldKey)) {
      const existingField = fieldByKey.get(col.mappedFieldKey)!;
      if (!existingField.excelHeader) {
        existingField.excelHeader = col.header;
      }
      if (!existingField.anchors.some((a) => normalizeBasic(a) === normalizeBasic(col.header))) {
        existingField.anchors = Array.from(new Set([col.header, ...existingField.anchors]));
      }
      return col;
    }

    // 2. Try semantic match against existing template fields + custom synonyms
    let bestField: FieldRule | null = null;
    let bestScore = 0;
    for (const f of nextFields) {
      const sem = explainFieldToLabel(
        f.key,
        f.label,
        f.anchors,
        col.header,
        customSynonyms,
        "balanced"
      );
      if (sem.score > bestScore) {
        bestScore = sem.score;
        bestField = f;
      }
    }

    if (bestField && bestScore >= 84) {
      if (!bestField.excelHeader) bestField.excelHeader = col.header;
      if (!bestField.anchors.some((a) => normalizeBasic(a) === normalizeBasic(col.header))) {
        bestField.anchors = Array.from(new Set([col.header, ...bestField.anchors]));
      }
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
      dynKey = `${dynKey}_${col.letter.toLowerCase()}`;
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
      anchors: Array.from(new Set([col.header, ...dynSynonyms])),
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
