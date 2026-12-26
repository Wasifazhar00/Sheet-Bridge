import React, { useCallback, useMemo, useRef, useState } from "react";
import {
  ArrowDown,
  ArrowUp,
  Check,
  Copy,
  Download,
  FileSpreadsheet,
  Plus,
  Search,
  Trash2,
  Upload,
} from "lucide-react";
import type { MasterRow, RawTextLogEntry, SheetTemplate } from "../types";
import { columnIndexToLetter, exportMasterCsv } from "../utils/excelEngine";
import { getDuplicateSignatures } from "../utils/validation";

interface MasterSheetRowItemProps {
  row: MasterRow;
  rowNum: number;
  isDup: boolean;
  fields: SheetTemplate["fields"];
  onCellChange: (rowId: string, fieldKey: string, value: string) => void;
  onDuplicate: (rowId: string) => void;
  onDelete: (rowId: string) => void;
}

const MasterSheetRowItem: React.FC<MasterSheetRowItemProps> = React.memo(
  ({ row, rowNum, isDup, fields, onCellChange, onDuplicate, onDelete }) => (
    <tr
      className={`transition-colors h-[38px] ${
        isDup ? "bg-[#FFFBEB]/60 hover:bg-[#FEF3C7]/40" : "hover:bg-[#F8FAFC]"
      }`}
    >
      <td
        title={isDup ? "Possible duplicate Account #, IBAN, or CNIC" : undefined}
        className={`px-2 text-center font-mono border-r border-[#E2E6EC] tabular-nums ${
          isDup ? "text-[#B45309] font-semibold bg-[#FEF3C7]/60" : "text-[#64748B] bg-[#FAFBFD]"
        }`}
      >
        {rowNum}
      </td>
      {fields.map((field) => {
        const isNum = field.type === "currency" || field.type === "number";
        return (
          <td key={`${row.id}-${field.key}`} className="p-0 border-r border-[#ECEFF4]">
            <input
              type="text"
              dir="auto"
              value={row.values[field.key] ?? ""}
              onChange={(e) => onCellChange(row.id, field.key, e.target.value)}
              className={`w-full h-[38px] px-3 bg-transparent text-xs text-[#0F172A] focus:bg-[#ECFDF3]/50 focus:outline-none focus:ring-1 focus:ring-inset focus:ring-[#106C43] ${
                isNum ? "text-right font-mono tabular-nums" : "text-start"
              }`}
            />
          </td>
        );
      })}
      <td className="px-3 text-[#475569] border-r border-[#ECEFF4] max-w-[200px] truncate">
        {row.sourceFile}
      </td>
      <td className="px-2 text-center whitespace-nowrap">
        <div className="inline-flex items-center gap-1">
          <button
            type="button"
            onClick={() => onDuplicate(row.id)}
            title="Duplicate row"
            aria-label={`Duplicate row ${rowNum}`}
            className="p-1 text-[#94A3B8] hover:text-[#106C43] transition-colors"
          >
            <Copy className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => onDelete(row.id)}
            title="Delete row"
            aria-label={`Delete row ${rowNum}`}
            className="p-1 text-[#94A3B8] hover:text-[#DC2626] transition-colors"
          >
            <Trash2 className="w-3.5 h-3.5" />
          </button>
        </div>
      </td>
    </tr>
  )
);

interface MasterSheetViewProps {
  templates: SheetTemplate[];
  activeTemplate: SheetTemplate;
  onSelectTemplate: (id: string) => void;
  rows: MasterRow[];
  rawLogs: RawTextLogEntry[];
  onUpdateCell: (rowId: string, fieldKey: string, value: string) => void;
  onAddBlankRow: () => void;
  onDuplicateRow: (rowId: string) => void;
  onDeleteRow: (rowId: string) => void;
  onClearSheet: () => void;
  onExportExcel: () => void;
  onImportExcel: (file: File) => void;
  onGoToExtract: () => void;
}

export const MasterSheetView: React.FC<MasterSheetViewProps> = ({
  templates,
  activeTemplate,
  onSelectTemplate,
  rows,
  rawLogs,
  onUpdateCell,
  onAddBlankRow,
  onDuplicateRow,
  onDeleteRow,
  onClearSheet,
  onExportExcel,
  onImportExcel,
  onGoToExtract,
}) => {
  const importRef = useRef<HTMLInputElement>(null);
  const [subTab, setSubTab] = useState<"data" | "log">("data");
  const [query, setQuery] = useState("");
  const [roleFilter, setRoleFilter] = useState<string>("all");
  const [sortCol, setSortCol] = useState<string | null>(null);
  const [sortDir, setSortDir] = useState<"asc" | "desc">("asc");
  const [copiedTsv, setCopiedTsv] = useState(false);
  const [confirmClear, setConfirmClear] = useState(false);

  const rowCallbacksRef = useRef({ onUpdateCell, onDuplicateRow, onDeleteRow });
  rowCallbacksRef.current = { onUpdateCell, onDuplicateRow, onDeleteRow };
  const handleRowCellChange = useCallback((rowId: string, fieldKey: string, value: string) => {
    rowCallbacksRef.current.onUpdateCell(rowId, fieldKey, value);
  }, []);
  const handleRowDuplicate = useCallback((rowId: string) => {
    rowCallbacksRef.current.onDuplicateRow(rowId);
  }, []);
  const handleRowDelete = useCallback((rowId: string) => {
    rowCallbacksRef.current.onDeleteRow(rowId);
  }, []);

  const templateRows = useMemo(
    () => rows.filter((r) => r.templateId === activeTemplate.id),
    [rows, activeTemplate.id]
  );

  const availableRoles = useMemo(() => {
    const set = new Set<string>();
    for (const r of templateRows) {
      if (r.applicantRole) set.add(r.applicantRole);
    }
    return Array.from(set);
  }, [templateRows]);

  const duplicateRowIds = useMemo(() => {
    const sigCounts = new Map<string, number>();
    for (const r of templateRows) {
      for (const sig of getDuplicateSignatures(r.values)) {
        sigCounts.set(sig, (sigCounts.get(sig) || 0) + 1);
      }
    }
    const dups = new Set<string>();
    for (const r of templateRows) {
      if (getDuplicateSignatures(r.values).some((s) => (sigCounts.get(s) || 0) > 1)) {
        dups.add(r.id);
      }
    }
    return dups;
  }, [templateRows]);

  const filteredRows = useMemo(() => {
    const q = query.trim().toLowerCase();
    const list = templateRows.filter((r) => {
      if (roleFilter !== "all" && (r.applicantRole || "") !== roleFilter) return false;
      if (!q) return true;
      if (r.sourceFile.toLowerCase().includes(q)) return true;
      return Object.values(r.values).some((v) => v.toLowerCase().includes(q));
    });

    if (!sortCol) return list;

    return [...list].sort((a, b) => {
      const av = sortCol === "__source" ? a.sourceFile : (a.values[sortCol] ?? "");
      const bv = sortCol === "__source" ? b.sourceFile : (b.values[sortCol] ?? "");
      const an = Number(av.replace(/[^0-9.-]/g, ""));
      const bn = Number(bv.replace(/[^0-9.-]/g, ""));
      const cmp =
        av !== "" && bv !== "" && Number.isFinite(an) && Number.isFinite(bn) && !/[a-zA-Z]/.test(av + bv)
          ? an - bn
          : av.localeCompare(bv, undefined, { numeric: true, sensitivity: "base" });
      return sortDir === "asc" ? cmp : -cmp;
    });
  }, [templateRows, query, roleFilter, sortCol, sortDir]);

  const toggleSort = (colKey: string) => {
    if (sortCol === colKey) {
      if (sortDir === "asc") setSortDir("desc");
      else {
        setSortCol(null);
        setSortDir("asc");
      }
    } else {
      setSortCol(colKey);
      setSortDir("asc");
    }
  };

  const handleCopyTsv = async () => {
    if (filteredRows.length === 0) return;
    const headers = [...activeTemplate.fields.map((f) => f.label), "Source PDF"];
    const cleanCell = (v: string) => String(v ?? "").replace(/[\t\r\n]+/g, " ").trim();
    const tsv = [
      headers.map(cleanCell).join("\t"),
      ...filteredRows.map((r) => [
        ...activeTemplate.fields.map((f) => cleanCell(r.values[f.key] ?? "")),
        cleanCell(r.sourceFile),
      ].join("\t")),
    ].join("\n");
    try {
      await navigator.clipboard.writeText(tsv);
      setCopiedTsv(true);
      window.setTimeout(() => setCopiedTsv(false), 1800);
    } catch {
      // Fallback ignored if clipboard permission unavailable
    }
  };

  const numericTotals = useMemo(() => {
    const totals: Record<string, number> = {};
    for (const field of activeTemplate.fields) {
      if (field.type === "currency" || field.type === "number") {
        let sum = 0;
        let hasAny = false;
        for (const r of filteredRows) {
          const raw = r.values[field.key] ?? "";
          if (raw.trim() === "") continue;
          const n = Number(String(raw).replace(/[^0-9.-]/g, ""));
          if (Number.isFinite(n)) {
            sum += n;
            hasAny = true;
          }
        }
        if (hasAny) totals[field.key] = sum;
      }
    }
    return totals;
  }, [activeTemplate.fields, filteredRows]);

  return (
    <div className="space-y-4">
      {/* Toolbar */}
      <div className="bg-white border border-[#E2E6EC] rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-3 min-w-0">
          <div className="flex items-center gap-1 p-1 bg-[#F1F5F9] rounded-md shrink-0">
            <button
              type="button"
              onClick={() => setSubTab("data")}
              className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                subTab === "data"
                  ? "bg-white text-[#0F172A] shadow-sm"
                  : "text-[#475569] hover:text-[#0F172A]"
              }`}
            >
              Master Data ({templateRows.length})
            </button>
            <button
              type="button"
              onClick={() => setSubTab("log")}
              className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                subTab === "log"
                  ? "bg-white text-[#0F172A] shadow-sm"
                  : "text-[#475569] hover:text-[#0F172A]"
              }`}
            >
              Raw Text Log ({rawLogs.length})
            </button>
          </div>

          <select
            value={activeTemplate.id}
            onChange={(e) => {
              onSelectTemplate(e.target.value);
              setSortCol(null);
              setRoleFilter("all");
            }}
            aria-label="Select master sheet template"
            className="px-2.5 py-1.5 text-xs font-medium text-[#0F172A] bg-white border border-[#D4DAE3] rounded-md focus:outline-none focus:ring-2 focus:ring-[#106C43]/30"
          >
            {templates.map((t) => (
              <option key={t.id} value={t.id}>
                {t.name}
              </option>
            ))}
          </select>

          {availableRoles.length > 0 && (
            <select
              value={roleFilter}
              onChange={(e) => setRoleFilter(e.target.value)}
              aria-label="Filter by applicant role"
              className="px-2.5 py-1.5 text-xs text-[#334155] bg-white border border-[#D4DAE3] rounded-md"
            >
              <option value="all">All roles</option>
              {availableRoles.map((role) => (
                <option key={role} value={role}>
                  {role}
                </option>
              ))}
            </select>
          )}

          <div className="relative">
            <Search className="w-3.5 h-3.5 text-[#64748B] absolute left-2.5 top-1/2 -translate-y-1/2" aria-hidden="true" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Search rows..."
              className="w-44 sm:w-52 pl-8 pr-3 py-1.5 text-xs bg-[#F8FAFC] border border-[#D4DAE3] rounded-md focus:outline-none focus:ring-2 focus:ring-[#106C43]/30"
            />
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <input
            ref={importRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) {
                onImportExcel(f);
                e.target.value = "";
              }
            }}
          />
          <button
            type="button"
            onClick={() => importRef.current?.click()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap"
          >
            <Upload className="w-3.5 h-3.5" aria-hidden="true" />
            Import .xlsx
          </button>
          <button
            type="button"
            onClick={onAddBlankRow}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap"
          >
            <Plus className="w-3.5 h-3.5" aria-hidden="true" />
            Add Row
          </button>
          <button
            type="button"
            onClick={handleCopyTsv}
            disabled={filteredRows.length === 0}
            title="Copy rows as tab-separated values to paste straight into Excel"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap disabled:opacity-40"
          >
            {copiedTsv ? (
              <>
                <Check className="w-3.5 h-3.5 text-[#106C43]" aria-hidden="true" />
                Copied
              </>
            ) : (
              <>
                <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                Copy Excel
              </>
            )}
          </button>
          <button
            type="button"
            onClick={() => exportMasterCsv(activeTemplate, filteredRows)}
            disabled={filteredRows.length === 0}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap disabled:opacity-40"
          >
            <Download className="w-3.5 h-3.5" aria-hidden="true" />
            CSV
          </button>
          <button
            type="button"
            onClick={onExportExcel}
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] transition-colors whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
            Export Excel
          </button>
        </div>
      </div>

      {/* Data Table */}
      {subTab === "data" ? (
        templateRows.length === 0 ? (
          <div className="bg-white border border-[#E2E6EC] rounded-lg px-8 py-14 text-center">
            <div className="w-12 h-12 mx-auto rounded-md bg-[#F1F5F9] text-[#475569] flex items-center justify-center">
              <FileSpreadsheet className="w-6 h-6" aria-hidden="true" />
            </div>
            <h3 className="mt-4 text-lg font-semibold text-[#0F172A]">
              No rows in {activeTemplate.name} yet
            </h3>
            <p className="mt-2 max-w-md mx-auto text-sm text-[#475569]">
              Drop a flat PDF in the extractor to populate this master sheet automatically, or import an existing Excel workbook (.xlsx / .csv) to match its exact columns.
            </p>
            <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
              <button
                type="button"
                onClick={onGoToExtract}
                className="px-4 py-2 text-sm font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] transition-colors whitespace-nowrap"
              >
                Upload PDF to fill sheet
              </button>
              <button
                type="button"
                onClick={() => importRef.current?.click()}
                className="px-4 py-2 text-sm font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap"
              >
                Import existing Excel
              </button>
            </div>
          </div>
        ) : (
          <div className="bg-white border border-[#E2E6EC] rounded-lg overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-xs">
                <thead>
                  {/* Excel column letter strip */}
                  <tr className="bg-[#F1F5F9] border-b border-[#E2E6EC] text-[#64748B] font-mono">
                    <th className="w-10 px-2 py-1.5 text-center border-r border-[#E2E6EC] font-medium">
                      #
                    </th>
                    {activeTemplate.fields.map((field, idx) => (
                      <th
                        key={`col-${field.id}`}
                        className="px-3 py-1.5 text-left border-r border-[#E2E6EC] font-medium min-w-[140px]"
                      >
                        {columnIndexToLetter(idx)}
                      </th>
                    ))}
                    <th className="px-3 py-1.5 text-left border-r border-[#E2E6EC] font-medium min-w-[160px]">
                      {columnIndexToLetter(activeTemplate.fields.length)}
                    </th>
                    <th className="w-20 px-2 py-1.5 text-center font-medium" />
                  </tr>
                  {/* Sortable Header labels */}
                  <tr className="bg-[#FAFBFD] border-b border-[#D4DAE3] text-[#0F172A]">
                    <th className="w-10 px-2 py-2.5 text-center border-r border-[#E2E6EC] font-semibold">
                      1
                    </th>
                    {activeTemplate.fields.map((field) => {
                      const isSorted = sortCol === field.key;
                      const isNum = field.type === "currency" || field.type === "number";
                      return (
                        <th
                          key={field.id}
                          className={`p-0 border-r border-[#E2E6EC] font-semibold whitespace-nowrap ${
                            isNum ? "text-right" : "text-left"
                          }`}
                        >
                          <button
                            type="button"
                            onClick={() => toggleSort(field.key)}
                            className={`w-full px-3 py-2.5 flex items-center gap-1 hover:bg-[#F1F5F9] transition-colors ${
                              isNum ? "justify-end" : "justify-between"
                            }`}
                          >
                            <span>{field.label}</span>
                            {isSorted &&
                              (sortDir === "asc" ? (
                                <ArrowUp className="w-3 h-3 text-[#106C43] shrink-0" />
                              ) : (
                                <ArrowDown className="w-3 h-3 text-[#106C43] shrink-0" />
                              ))}
                          </button>
                        </th>
                      );
                    })}
                    <th className="p-0 border-r border-[#E2E6EC] font-semibold whitespace-nowrap text-left">
                      <button
                        type="button"
                        onClick={() => toggleSort("__source")}
                        className="w-full px-3 py-2.5 flex items-center justify-between gap-1 hover:bg-[#F1F5F9] transition-colors"
                      >
                        <span>Source PDF</span>
                        {sortCol === "__source" &&
                          (sortDir === "asc" ? (
                            <ArrowUp className="w-3 h-3 text-[#106C43] shrink-0" />
                          ) : (
                            <ArrowDown className="w-3 h-3 text-[#106C43] shrink-0" />
                          ))}
                      </button>
                    </th>
                    <th className="w-20 px-2 py-2.5 text-center font-semibold">
                      Actions
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#ECEFF4]">
                  {filteredRows.map((row, rIdx) => (
                    <MasterSheetRowItem
                      key={row.id}
                      row={row}
                      rowNum={rIdx + 2}
                      isDup={duplicateRowIds.has(row.id)}
                      fields={activeTemplate.fields}
                      onCellChange={handleRowCellChange}
                      onDuplicate={handleRowDuplicate}
                      onDelete={handleRowDelete}
                    />
                  ))}
                </tbody>
                {/* Live summary row matching Excel formula export */}
                <tfoot>
                  <tr className="bg-[#F8FAFC] border-t border-[#D4DAE3] font-semibold text-[#0F172A] h-[38px]">
                    <td className="px-2 text-center font-mono text-[#64748B] border-r border-[#E2E6EC]">
                      Σ
                    </td>
                    {activeTemplate.fields.map((field, idx) => {
                      const hasTotal = field.key in numericTotals;
                      return (
                        <td
                          key={`sum-${field.id}`}
                          className={`px-3 border-r border-[#ECEFF4] font-mono tabular-nums ${
                            hasTotal ? "text-right text-[#106C43]" : "text-left text-[#475569]"
                          }`}
                        >
                          {idx === 0
                            ? `${filteredRows.length} ${filteredRows.length === 1 ? "row" : "rows"}`
                            : hasTotal
                            ? numericTotals[field.key].toLocaleString(undefined, {
                                minimumFractionDigits: field.type === "currency" ? 2 : 0,
                                maximumFractionDigits: 2,
                              })
                            : ""}
                        </td>
                      );
                    })}
                    <td className="px-3 text-[11px] font-normal text-[#64748B] border-r border-[#ECEFF4]">
                      Exported with SUM() formulas
                    </td>
                    <td />
                  </tr>
                </tfoot>
              </table>
            </div>

            <div className="px-4 py-2.5 border-t border-[#ECEFF4] bg-[#FAFBFD] flex flex-wrap items-center justify-between gap-2 text-xs text-[#64748B]">
              <span>
                Click any header to sort · Click any cell to edit ·
                {duplicateRowIds.size > 0 && (
                  <span className="text-[#B45309] font-medium ml-1">
                    {duplicateRowIds.size} duplicate {duplicateRowIds.size === 1 ? "row" : "rows"} highlighted
                  </span>
                )}
                {duplicateRowIds.size === 0 && " Saved locally on this PC"}
              </span>
              {!confirmClear ? (
                <button
                  type="button"
                  onClick={() => setConfirmClear(true)}
                  className="text-[#DC2626] hover:underline font-medium"
                >
                  Clear sheet rows
                </button>
              ) : (
                <div className="flex items-center gap-2">
                  <span className="text-[#991B1B] font-medium">
                    Remove all {templateRows.length} rows?
                  </span>
                  <button
                    type="button"
                    onClick={() => {
                      onClearSheet();
                      setConfirmClear(false);
                    }}
                    className="px-2 py-0.5 text-white bg-[#DC2626] rounded font-medium"
                  >
                    Confirm
                  </button>
                  <button
                    type="button"
                    onClick={() => setConfirmClear(false)}
                    className="px-2 py-0.5 text-[#334155] border border-[#D4DAE3] bg-white rounded"
                  >
                    Cancel
                  </button>
                </div>
              )}
            </div>
          </div>
        )
      ) : (
        /* Raw Text Log Tab */
        <div className="bg-white border border-[#E2E6EC] rounded-lg overflow-hidden">
          {rawLogs.length === 0 ? (
            <div className="px-8 py-12 text-center text-sm text-[#64748B]">
              No raw PDF text logs yet. Logs are recorded automatically when you extract PDFs.
            </div>
          ) : (
            <div className="divide-y divide-[#ECEFF4]">
              {rawLogs.map((log) => (
                <div key={log.id} className="p-4 space-y-1.5">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="text-xs font-semibold text-[#0F172A]">
                      {log.sourceFile}
                    </span>
                    <span className="text-xs text-[#64748B] tabular-nums">
                      {log.templateName}
                      <span className="mx-1.5" aria-hidden="true">·</span>
                      {log.pageCount}p
                      <span className="mx-1.5" aria-hidden="true">·</span>
                      {log.charCount.toLocaleString()} chars
                      <span className="mx-1.5" aria-hidden="true">·</span>
                      {new Date(log.extractedAt).toLocaleString()}
                    </span>
                  </div>
                  <pre className="text-[11px] font-mono text-[#475569] bg-[#F8FAFC] border border-[#ECEFF4] rounded p-3 overflow-x-auto max-h-36 whitespace-pre-wrap">
                    {log.textPreview}
                  </pre>
                </div>
              ))}
            </div>
          )}
        </div>
      )}
    </div>
  );
};
