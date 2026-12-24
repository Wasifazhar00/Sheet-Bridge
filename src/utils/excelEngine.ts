import * as XLSX from "xlsx";
import type { FieldRule, MasterRow, RawTextLogEntry, SheetTemplate } from "../types";

export function columnIndexToLetter(index: number): string {
  let letter = "";
  let temp = index;
  while (temp >= 0) {
    letter = String.fromCharCode((temp % 26) + 65) + letter;
    temp = Math.floor(temp / 26) - 1;
  }
  return letter;
}

function toSlugKey(label: string, idx: number): string {
  const slug = label
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, "_")
    .replace(/^_+|_+$/g, "");
  return slug ? `${slug}_${idx + 1}` : `column_${idx + 1}`;
}

export function exportMasterWorkbook(
  template: SheetTemplate,
  rows: MasterRow[],
  rawLogs: RawTextLogEntry[]
): void {
  const wb = XLSX.utils.book_new();

  // Sheet 1: Master Data
  const headers = [
    ...template.fields.map((f) => f.label),
    "Source PDF",
    "Added Date",
  ];

  const dataRows = rows.map((row) => {
    const out: (string | number)[] = template.fields.map((field) => {
      const val = row.values[field.key] ?? "";
      if ((field.type === "currency" || field.type === "number") && val !== "") {
        const num = Number(String(val).replace(/[^0-9.-]/g, ""));
        if (Number.isFinite(num)) return num;
      }
      return val;
    });
    out.push(row.sourceFile);
    out.push(new Date(row.addedAt).toLocaleString());
    return out;
  });

  const aoa: (string | number | { f: string; t?: string })[][] = [headers, ...dataRows];

  // Append live Excel formula Summary row if there are rows
  if (rows.length > 0) {
    const summaryRow: (string | number | { f: string })[] = template.fields.map((field, idx) => {
      const col = columnIndexToLetter(idx);
      const lastDataRow = rows.length + 1;
      if (idx === 0) return `Total (${rows.length} rows)`;
      if (field.type === "currency" || field.type === "number") {
        return { f: `SUM(${col}2:${col}${lastDataRow})` };
      }
      return "";
    });
    summaryRow.push("");
    summaryRow.push("");
    aoa.push(summaryRow);
  }

  const masterWs = XLSX.utils.aoa_to_sheet(aoa);

  // Format currency/number columns cleanly
  template.fields.forEach((field, cIdx) => {
    if (field.type === "currency" || field.type === "number") {
      const format = field.type === "currency" ? "#,##0.00" : "#,##0.##";
      for (let rIdx = 1; rIdx <= rows.length + 1; rIdx++) {
        const addr = XLSX.utils.encode_cell({ r: rIdx, c: cIdx });
        const cell = masterWs[addr];
        if (cell && (cell.t === "n" || cell.f)) {
          cell.z = format;
        }
      }
    }
  });

  // Auto-size columns
  masterWs["!cols"] = headers.map((h, cIdx) => {
    let maxLen = h.length;
    for (const r of dataRows) {
      const v = String(r[cIdx] ?? "");
      if (v.length > maxLen) maxLen = v.length;
    }
    return { wch: Math.min(Math.max(maxLen + 4, 14), 42) };
  });

  const safeSheetName = (template.sheetName || template.name || "Master_Data")
    .replace(/[\\/?*[\]:]/g, "_")
    .slice(0, 31);
  XLSX.utils.book_append_sheet(wb, masterWs, safeSheetName);

  // Sheet 2: Raw Extracted Text Log
  const logHeaders = ["Source PDF", "Template", "Pages", "Characters", "Extracted At", "Text Preview"];
  const logRows = rawLogs.map((l) => [
    l.sourceFile,
    l.templateName,
    l.pageCount,
    l.charCount,
    new Date(l.extractedAt).toLocaleString(),
    l.textPreview.slice(0, 1000),
  ]);
  const logWs = XLSX.utils.aoa_to_sheet([logHeaders, ...logRows]);
  logWs["!cols"] = [
    { wch: 28 },
    { wch: 20 },
    { wch: 8 },
    { wch: 12 },
    { wch: 22 },
    { wch: 64 },
  ];
  XLSX.utils.book_append_sheet(wb, logWs, "Raw_Text_Log");

  // Sheet 3: Field Rules Schema
  const ruleHeaders = ["Column", "Field Label", "Key", "Type", "Required", "Anchor Keywords", "Regex Pattern"];
  const ruleRows = template.fields.map((f, idx) => [
    columnIndexToLetter(idx),
    f.label,
    f.key,
    f.type,
    f.required ? "Yes" : "No",
    f.anchors.join(", "),
    f.regex || "",
  ]);
  const ruleWs = XLSX.utils.aoa_to_sheet([ruleHeaders, ...ruleRows]);
  ruleWs["!cols"] = [
    { wch: 8 },
    { wch: 22 },
    { wch: 20 },
    { wch: 12 },
    { wch: 10 },
    { wch: 38 },
    { wch: 38 },
  ];
  XLSX.utils.book_append_sheet(wb, ruleWs, "Field_Rules");

  const now = new Date();
  const dateStamp = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
  XLSX.writeFile(wb, `${safeSheetName}_${dateStamp}.xlsx`);
}

export function exportMasterCsv(template: SheetTemplate, rows: MasterRow[]): void {
  const headers = [...template.fields.map((f) => f.label), "Source PDF", "Added Date"];
  const dataRows = rows.map((row) => [
    ...template.fields.map((f) => row.values[f.key] ?? ""),
    row.sourceFile,
    new Date(row.addedAt).toLocaleString(),
  ]);
  const ws = XLSX.utils.aoa_to_sheet([headers, ...dataRows]);
  const csv = XLSX.utils.sheet_to_csv(ws);
  // Prepend UTF-8 BOM so Microsoft Excel on Windows renders Urdu/Arabic script correctly
  const blob = new Blob(["\uFEFF" + csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  const safeName = (template.sheetName || "Master_Data").replace(/[^a-zA-Z0-9_-]/g, "_");
  const now = new Date();
  const dateStamp = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
  a.download = `${safeName}_${dateStamp}.csv`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export interface ImportedSheetResult {
  template: SheetTemplate;
  rows: MasterRow[];
  sheetName: string;
}

/**
 * Reads an existing Excel (.xlsx / .xls) or CSV master sheet so the user can
 * import its exact column headers and existing rows, then auto-fill new PDF rows into it.
 */
export async function importExistingMasterSheet(file: File): Promise<ImportedSheetResult> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: "array" });
  const firstSheetName = wb.SheetNames[0];
  if (!firstSheetName) {
    throw new Error("The selected spreadsheet has no sheets.");
  }

  const ws = wb.Sheets[firstSheetName];
  const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: "" });
  if (aoa.length === 0) {
    throw new Error("The first sheet is empty.");
  }

  const rawHeaders = (aoa[0] as unknown[]).map((h) => String(h ?? "").trim());
  const validHeaders = rawHeaders
    .map((label, idx) => ({ label, idx }))
    .filter((h) => h.label.length > 0 && h.label !== "Source PDF" && h.label !== "Added Date");

  if (validHeaders.length === 0) {
    throw new Error("No column headers found in row 1 of the spreadsheet.");
  }

  const fields: FieldRule[] = validHeaders.map((h, i) => {
    const lower = h.label.toLowerCase();
    const isCurrency = /total|amount|price|cost|tax|vat|gst|subtotal|salary|rate|balance|fee|shipping/.test(lower);
    const isDate = /date|day|issued|due/.test(lower);
    const isEmail = /email|e-mail/.test(lower);
    const isPhone = /phone|tel|mobile/.test(lower);
    const isNumber = /qty|quantity|count|packages|units|weight/.test(lower);

    return {
      id: `imp-${Date.now()}-${i}`,
      key: toSlugKey(h.label, i),
      label: h.label,
      type: isCurrency
        ? "currency"
        : isDate
        ? "date"
        : isEmail
        ? "email"
        : isPhone
        ? "phone"
        : isNumber
        ? "number"
        : "text",
      required: i < 2,
      anchors: [h.label.toLowerCase()],
      regex: "",
    };
  });

  const baseName = file.name.replace(/\.(xlsx|xls|csv)$/i, "");
  const templateId = `tpl-imp-${Date.now()}`;
  const template: SheetTemplate = {
    id: templateId,
    name: baseName,
    sheetName: firstSheetName.slice(0, 31),
    description: `Imported columns from ${file.name}.`,
    detectKeywords: fields.slice(0, 5).map((f) => f.label.toLowerCase()),
    fields,
    isCustom: true,
  };

  const rows: MasterRow[] = [];
  for (let r = 1; r < aoa.length; r++) {
    const rawRow = aoa[r] as unknown[];
    const hasAny = rawRow.some((cell) => String(cell ?? "").trim() !== "");
    if (!hasAny) continue;

    // Skip exported summary rows
    const firstVal = String(rawRow[0] ?? "");
    if (/^Total\s*\(\d+\s*rows\)/i.test(firstVal)) continue;

    const values: Record<string, string> = {};
    validHeaders.forEach((h, i) => {
      values[fields[i].key] = String(rawRow[h.idx] ?? "").trim();
    });

    rows.push({
      id: `row-imp-${Date.now()}-${r}`,
      templateId,
      sourceFile: file.name,
      addedAt: new Date().toISOString(),
      pageCount: 0,
      values,
    });
  }

  return { template, rows, sheetName: firstSheetName };
}
