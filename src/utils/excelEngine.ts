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
  a.style.display = "none";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  window.setTimeout(() => URL.revokeObjectURL(url), 15000);
}

export interface ImportedSheetResult {
  template: SheetTemplate;
  rows: MasterRow[];
  sheetName: string;
}

function findBestMasterSheetName(wb: XLSX.WorkBook): string {
  const names = wb.SheetNames || [];
  if (names.length === 0) return "";
  const exactData = names.find((n) => /^(data|master|master[\s_-]*data|records|database)$/i.test(n.trim()));
  if (exactData) return exactData;
  const fuzzyData = names.find((n) => /(master|data|customer|applicant|records)/i.test(n));
  return fuzzyData || names[0];
}

function detectHorizontalHeaderRowIdx(aoa: unknown[][]): number {
  const limit = Math.min(aoa.length, 20);
  let bestIdx = -1;
  let bestScore = -1;
  for (let r = 0; r < limit; r++) {
    const row = aoa[r] || [];
    const nonEmpty = row.map((v) => String(v ?? "").trim()).filter(Boolean);
    if (nonEmpty.length < 2) continue;
    const shortLabels = nonEmpty.filter((v) => v.length >= 2 && v.length <= 42);
    const unique = new Set(shortLabels.map((v) => v.toLowerCase()));
    const score = unique.size * 3 + shortLabels.length - (r * 0.25);
    if (unique.size >= 2 && score > bestScore) {
      bestScore = score;
      bestIdx = r;
    }
  }
  return bestIdx;
}

function detectVerticalKvPairs(
  aoa: unknown[][]
): { labelCol: number; valueCol: number; pairs: { rowIdx: number; label: string; value: string }[] } | null {
  const colPairVotes = new Map<string, number>();
  const rowLimit = Math.min(aoa.length, 250);
  for (let r = 0; r < rowLimit; r++) {
    const row = aoa[r] || [];
    for (let c = 0; c < Math.min(row.length - 1, 16); c++) {
      const lbl = String(row[c] ?? "").trim();
      const val = String(row[c + 1] ?? "").trim();
      if (!lbl || lbl.length < 2 || lbl.length > 52) continue;
      if (/^\d+$/.test(lbl)) continue;
      const lblWords = lbl.split(/\s+/).length;
      if (lblWords > 8) continue;
      const key = `${c}:${c + 1}`;
      colPairVotes.set(key, (colPairVotes.get(key) || 0) + (val ? 2 : 1));
    }
  }

  let bestPairKey = "";
  let bestVotes = 0;
  for (const [k, v] of colPairVotes.entries()) {
    if (v > bestVotes) {
      bestVotes = v;
      bestPairKey = k;
    }
  }
  if (!bestPairKey || bestVotes < 6) return null;

  const [lcStr, vcStr] = bestPairKey.split(":");
  const labelCol = Number(lcStr);
  const valueCol = Number(vcStr);
  const pairs: { rowIdx: number; label: string; value: string }[] = [];
  for (let r = 0; r < rowLimit; r++) {
    const row = aoa[r] || [];
    const rawLbl = String(row[labelCol] ?? "").replace(/[:：]+$/, "").trim();
    const rawVal = String(row[valueCol] ?? "").trim();
    if (!rawLbl || rawLbl.length < 2 || rawLbl.length > 60) continue;
    // Skip section banner rows (ALL CAPS banners with empty value and no field tokens)
    if (!rawVal && rawLbl === rawLbl.toUpperCase() && rawLbl.length > 14 && /DETAILS|INFORMATION|SECTION/i.test(rawLbl)) {
      continue;
    }
    pairs.push({ rowIdx: r, label: rawLbl, value: rawVal });
  }
  return pairs.length >= 5 ? { labelCol, valueCol, pairs } : null;
}

function inferFieldType(label: string): FieldRule["type"] {
  const lower = label.toLowerCase();
  if (/total|amount|price|cost|tax|vat|gst|subtotal|salary|income|rate|balance|fee|shipping/.test(lower)) return "currency";
  if (/date|dob|birth|day|issued|due|expiry/.test(lower)) return "date";
  if (/email|e-mail/.test(lower)) return "email";
  if (/phone|tel|mobile|cell|contact/.test(lower)) return "phone";
  if (/qty|quantity|count|packages|units|weight/.test(lower)) return "number";
  return "text";
}

/**
 * Reads an existing Excel (.xlsx / .xls) or CSV master sheet so the user can
 * import its exact column headers and existing rows, handling both horizontal tables
 * (even with offset headers) and vertical Key-Value ("Label | Value") Master Data sheets.
 */
export async function importExistingMasterSheet(file: File): Promise<ImportedSheetResult> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: "array" });
  const targetSheetName = findBestMasterSheetName(wb);
  if (!targetSheetName) {
    throw new Error("The selected spreadsheet has no sheets.");
  }

  const ws = wb.Sheets[targetSheetName];
  const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: "" });
  if (aoa.length === 0) {
    throw new Error(`Sheet "${targetSheetName}" is empty.`);
  }

  const baseName = file.name.replace(/\.(xlsx|xls|csv)$/i, "");
  const templateId = `tpl-imp-${Date.now()}`;

  // Try vertical Key-Value Master sheet first when few columns span many labeled rows
  const verticalKv = detectVerticalKvPairs(aoa);
  const headerRowIdx = detectHorizontalHeaderRowIdx(aoa);
  const horizColCount =
    headerRowIdx >= 0
      ? (aoa[headerRowIdx] || []).filter((c) => String(c ?? "").trim().length > 0).length
      : 0;

  if (verticalKv && (horizColCount <= 3 || verticalKv.pairs.length >= horizColCount * 2)) {
    const fields: FieldRule[] = verticalKv.pairs.map((p, i) => ({
      id: `imp-${Date.now()}-${i}`,
      key: toSlugKey(p.label, i),
      label: p.label,
      type: inferFieldType(p.label),
      required: i < 2,
      anchors: [p.label.toLowerCase()],
      regex: "",
    }));

    const template: SheetTemplate = {
      id: templateId,
      name: baseName,
      sheetName: targetSheetName.slice(0, 31),
      description: `Imported vertical Master sheet from ${file.name}.`,
      detectKeywords: fields.slice(0, 6).map((f) => f.label.toLowerCase()),
      fields,
      isCustom: true,
    };

    const rowValues: Record<string, string> = {};
    let hasValue = false;
    verticalKv.pairs.forEach((p, i) => {
      rowValues[fields[i].key] = p.value;
      if (p.value) hasValue = true;
    });

    const rows: MasterRow[] = hasValue
      ? [
          {
            id: `row-imp-${Date.now()}-0`,
            templateId,
            sourceFile: file.name,
            addedAt: new Date().toISOString(),
            pageCount: 0,
            values: rowValues,
          },
        ]
      : [];

    return { template, rows, sheetName: targetSheetName };
  }

  const effectiveHeaderIdx = headerRowIdx >= 0 ? headerRowIdx : 0;
  const rawHeaders = ((aoa[effectiveHeaderIdx] || []) as unknown[]).map((h) => String(h ?? "").trim());
  const validHeaders = rawHeaders
    .map((label, idx) => ({ label, idx }))
    .filter((h) => h.label.length > 0 && h.label !== "Source PDF" && h.label !== "Added Date");

  if (validHeaders.length === 0) {
    throw new Error(`No column headers found in "${targetSheetName}".`);
  }

  const fields: FieldRule[] = validHeaders.map((h, i) => ({
    id: `imp-${Date.now()}-${i}`,
    key: toSlugKey(h.label, i),
    label: h.label,
    type: inferFieldType(h.label),
    required: i < 2,
    anchors: [h.label.toLowerCase()],
    regex: "",
  }));

  const template: SheetTemplate = {
    id: templateId,
    name: baseName,
    sheetName: targetSheetName.slice(0, 31),
    description: `Imported columns from ${file.name}.`,
    detectKeywords: fields.slice(0, 5).map((f) => f.label.toLowerCase()),
    fields,
    isCustom: true,
  };

  const rows: MasterRow[] = [];
  for (let r = effectiveHeaderIdx + 1; r < aoa.length; r++) {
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

  return { template, rows, sheetName: targetSheetName };
}
