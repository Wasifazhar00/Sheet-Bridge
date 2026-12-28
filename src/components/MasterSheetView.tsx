import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  ArrowDown,
  ArrowUp,
  Check,
  ChevronLeft,
  ChevronRight,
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

const PAGE_SIZE = 25;

function cleanCellDisplay(raw: string | undefined): string {
  if (raw === undefined || raw === null) return "";
  const s = String(raw).trim();
  if (s === "undefined" || s === "null" || s === "[object Object]") return "";
  return s
    .replace(/_x000[da]_/gi, " ")
    .replace(/_x0009_/gi, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/\s+/g, " ")
    .trim();
}

interface MasterSheetRowItemProps {
  row: MasterRow;
  rowNum: number;
  isDup: boolean;
  fields: SheetTemplate["fields"];
  editingFieldKey: string | null;
  onStartEdit: (rowId: string, fieldKey: string) => void;
  onStopEdit: () => void;
  onCellChange: (rowId: string, fieldKey: string, value: string) => void;
  onDuplicate: (rowId: string) => void;
  onDelete: (rowId: string) => void;
}

const MasterSheetRowItem: React.FC<MasterSheetRowItemProps> = React.memo(
  ({
    row,
    rowNum,
    isDup,
    fields,
    editingFieldKey,
    onStartEdit,
    onStopEdit,
    onCellChange,
    onDuplicate,
    onDelete,
  }) => (
    <tr
      className={`transition-colors h-[38px] ${
        isDup ? "bg-[#FFFBEB]/60 hover:bg-[#FEF3C7]/40" : "hover:bg-[#F8FAFC]"
      }`}
    >
      <td
        title={isDup ? "Possible duplicate Account #, IBAN, or CNIC" : undefined}
        className={`px-2 text-center font-mono border-r border-[#E2E8F0] tabular-nums ${
          isDup ? "text-[#B45309] font-semibold bg-[#FEF3C7]/60" : "text-[#64748B] bg-[#F8FAFC]"
        }`}
      >
        {rowNum}
      </td>
      {fields.map((field) => {
        const isNum = field.type === "currency" || field.type === "number";
        const isEditing = editingFieldKey === field.key;
        const val = row.values[field.key] ?? "";
        const displayVal = cleanCellDisplay(val);
        return (
          <td key={`${row.id}-${field.key}`} className="p-0 border-r border-[#F1F5F9]">
            {isEditing ? (
              <input
                autoFocus
                type="text"
                dir="auto"
                value={val}
                onChange={(e) => onCellChange(row.id, field.key, e.target.value)}
                onBlur={onStopEdit}
                onKeyDown={(e) => {
                  if (e.key === "Enter" || e.key === "Escape") {
                    onStopEdit();
                  }
                }}
                className={`w-full h-[38px] px-3 bg-[#EDF7F2]/60 text-xs text-[#0F172A] focus:outline-none focus:ring-1 focus:ring-inset focus:ring-[#0C6B41] ${
                  isNum ? "text-right font-mono tabular-nums" : "text-start"
                }`}
              />
            ) : (
              <button
                type="button"
                onClick={() => onStartEdit(row.id, field.key)}
                title={`Click to edit ${field.label}`}
                className={`w-full h-[38px] px-3 text-xs truncate hover:bg-[#F1F5F9]/70 transition-colors cursor-text ${
                  isNum ? "text-right font-mono tabular-nums" : "text-left"
                } ${displayVal ? "text-[#0F172A]" : "text-[#CBD5E1]"}`}
              >
                <span dir="auto" className="block truncate max-w-[220px]">
                  {displayVal || "—"}
                </span>
              </button>
            )}
          </td>
        );
      })}
      <td className="px-3 text-[#475569] border-r border-[#F1F5F9] max-w-[200px] truncate">
        {row.sourceFile}
      </td>
      <td className="px-2 text-center whitespace-nowrap">
        <div className="inline-flex items-center gap-1">
          <button
            type="button"
            onClick={() => onDuplicate(row.id)}
            title="Create a copy of this customer row directly below (useful for joint account holders sharing details)"
            aria-label={`Duplicate row ${rowNum}`}
            className="p-1 text-[#94A3B8] hover:text-[#0C6B41] transition-colors"
          >
            <Copy className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={() => onDelete(row.id)}
            title="Delete this single customer row from your Master Sheet register"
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
  excelMappedKeys?: Set<string>;
  hasActiveWorkbook?: boolean;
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
  excelMappedKeys,
  hasActiveWorkbook = false,
}) => {
  const importRef = useRef<HTMLInputElement>(null);
  const [subTab, setSubTab] = useState<"data" | "log">("data");
  const [query, setQuery] = useState("");
  const [roleFilter, setRoleFilter] = useState<string>("all");
  const [sortCol, setSortCol] = useState<string | null>(null);
  const [sortDir, setSortDir] = useState<"asc" | "desc">("asc");
  const [copiedTsv, setCopiedTsv] = useState(false);
  const [confirmClear, setConfirmClear] = useState(false);
  const [showAllCols, setShowAllCols] = useState(false);
  const [pageIdx, setPageIdx] = useState(0);
  const [editingCell, setEditingCell] = useState<{ rowId: string; fieldKey: string } | null>(null);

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
  const handleStartEditCell = useCallback((rowId: string, fieldKey: string) => {
    setEditingCell({ rowId, fieldKey });
  }, []);
  const handleStopEditCell = useCallback(() => {
    setEditingCell(null);
  }, []);

  const templateRows = useMemo(
    () => rows.filter((r) => r.templateId === activeTemplate.id),
    [rows, activeTemplate.id]
  );

  // When a real Excel workbook is linked, show only Excel Data Sheet columns by default (prevents unrelated 45+ template clutter)
  const displayFields = useMemo(() => {
    if (showAllCols || !hasActiveWorkbook || !excelMappedKeys || excelMappedKeys.size === 0) {
      return activeTemplate.fields;
    }
    const filtered = activeTemplate.fields.filter((f) => excelMappedKeys.has(f.key));
    return filtered.length > 0 ? filtered : activeTemplate.fields;
  }, [activeTemplate.fields, showAllCols, hasActiveWorkbook, excelMappedKeys]);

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

  const totalPages = Math.max(1, Math.ceil(filteredRows.length / PAGE_SIZE));
  useEffect(() => {
    setPageIdx((p) => (p >= totalPages ? Math.max(0, totalPages - 1) : p));
  }, [totalPages]);

  const pagedRows = useMemo(() => {
    const start = pageIdx * PAGE_SIZE;
    return filteredRows.slice(start, start + PAGE_SIZE);
  }, [filteredRows, pageIdx]);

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
    const headers = [...displayFields.map((f) => f.label), "Source PDF"];
    const cleanCell = (v: string) => cleanCellDisplay(v).replace(/\t/g, " ");
    const tsv = [
      headers.map(cleanCell).join("\t"),
      ...filteredRows.map((r) => [
        ...displayFields.map((f) => cleanCell(r.values[f.key] ?? "")),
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
    for (const field of displayFields) {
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
  }, [displayFields, filteredRows]);

  return (
    <div className="space-y-4">
      {/* Toolbar */}
      <div className="sb-surface px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2.5 min-w-0">
          <div className="sb-seg shrink-0">
            <button
              type="button"
              data-active={subTab === "data" ? "true" : "false"}
              onClick={() => setSubTab("data")}
              title="View, search, sort, and edit your structured Master Sheet customer rows"
              className="sb-seg-btn"
            >
              Master Data ({templateRows.length})
            </button>
            <button
              type="button"
              data-active={subTab === "log" ? "true" : "false"}
              onClick={() => setSubTab("log")}
              title="Inspect the raw text extracted from every processed PDF for verification"
              className="sb-seg-btn"
            >
              Raw Text Log ({rawLogs.length})
            </button>
          </div>

          <span className="sb-divider hidden sm:inline-block" aria-hidden="true" />

          <select
            value={activeTemplate.id}
            onChange={(e) => {
              onSelectTemplate(e.target.value);
              setSortCol(null);
              setRoleFilter("all");
            }}
            aria-label="Select master sheet template"
            className="sb-select"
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
              className="sb-select"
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
              onChange={(e) => {
                setQuery(e.target.value);
                setPageIdx(0);
              }}
              placeholder="Search rows..."
              className="w-44 sm:w-52 h-8.5 pl-8 pr-3 text-xs bg-[#F8FAFC] border border-[#DCE4EC] rounded-lg focus:outline-none focus:border-[#0C6B41] focus:bg-white focus:ring-2 focus:ring-[#0C6B41]/15 transition-all"
            />
          </div>

          {hasActiveWorkbook && excelMappedKeys && excelMappedKeys.size > 0 && (
            <button
              type="button"
              onClick={() => setShowAllCols((v) => !v)}
              aria-pressed={showAllCols}
              title={
                showAllCols
                  ? "Showing all template columns — click to show only columns present in your active Excel Data sheet."
                  : "Showing only your active Excel Data sheet columns — click to inspect all template columns."
              }
              className="sb-toggle"
            >
              <span>{showAllCols ? `All Cols (${activeTemplate.fields.length})` : `Excel Sheet Cols (${displayFields.length})`}</span>
            </button>
          )}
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
          <div className="sb-btn-group">
            <button
              type="button"
              onClick={() => importRef.current?.click()}
              title="Import rows from an existing .xlsx, .xls, or .csv spreadsheet into this Master Sheet"
            >
              <Upload className="w-3.5 h-3.5 text-[#475569]" aria-hidden="true" />
              <span>Import .xlsx</span>
            </button>
            <button
              type="button"
              onClick={onAddBlankRow}
              title="Add a blank customer row so you can enter details manually without uploading a PDF"
            >
              <Plus className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
              <span>Add Row</span>
            </button>
          </div>

          <div className="sb-btn-group">
            <button
              type="button"
              onClick={handleCopyTsv}
              disabled={filteredRows.length === 0}
              title="Copy all visible rows as tab-separated values so you can paste them straight into Microsoft Excel with Ctrl+V"
            >
              {copiedTsv ? (
                <>
                  <Check className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                  <span>Copied</span>
                </>
              ) : (
                <>
                  <Copy className="w-3.5 h-3.5 text-[#475569]" aria-hidden="true" />
                  <span>Copy Excel</span>
                </>
              )}
            </button>
            <button
              type="button"
              onClick={() => exportMasterCsv(activeTemplate, filteredRows)}
              disabled={filteredRows.length === 0}
              title="Download all visible Master Sheet rows as a plain CSV spreadsheet file"
            >
              <Download className="w-3.5 h-3.5 text-[#475569]" aria-hidden="true" />
              <span>CSV</span>
            </button>
          </div>

          <span className="sb-divider hidden sm:inline-block" aria-hidden="true" />

          <button
            type="button"
            onClick={onExportExcel}
            title="Export this Master Sheet register to a formatted Excel .xlsx file with SUM() totals (Ctrl+S)"
            className="sb-btn-primary"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Export Excel</span>
          </button>
        </div>
      </div>

      {/* Data Table */}
      {subTab === "data" ? (
        templateRows.length === 0 ? (
          <div className="bg-white border border-[#E2E8F0] rounded-xl px-8 py-14 text-center">
            <div className="w-12 h-12 mx-auto rounded-xl bg-[#EDF7F2] text-[#0C6B41] flex items-center justify-center">
              <FileSpreadsheet className="w-6 h-6" aria-hidden="true" />
            </div>
            <h3 className="mt-4 text-base font-semibold text-[#0F172A] tracking-tight">
              No rows in {activeTemplate.name} yet
            </h3>
            <p className="mt-1.5 max-w-md mx-auto text-xs text-[#64748B] leading-relaxed">
              Drop a PDF in Extract PDF to populate this register automatically, or import an existing Excel/CSV file.
            </p>
            <div className="mt-6 flex flex-wrap items-center justify-center gap-2.5">
              <button
                type="button"
                onClick={onGoToExtract}
                title="Jump to Extract PDF to upload customer PDFs and populate this Master Sheet automatically"
                className="px-4 py-2 text-xs font-medium text-white bg-[#0C6B41] rounded-lg hover:bg-[#095534] transition-colors whitespace-nowrap"
              >
                Upload PDF to fill sheet
              </button>
              <button
                type="button"
                onClick={() => importRef.current?.click()}
                title="Load rows from an existing Excel or CSV file into this Master Sheet register"
                className="px-4 py-2 text-xs font-medium text-[#334155] bg-white border border-[#CBD5E1] rounded-lg hover:bg-[#F8FAFC] transition-colors whitespace-nowrap"
              >
                Import existing Excel
              </button>
            </div>
          </div>
        ) : (
          <div className="bg-white border border-[#E2E8F0] rounded-xl overflow-hidden">
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-xs">
                <thead>
                  {/* Excel column letter strip */}
                  <tr className="bg-[#F1F5F9] border-b border-[#E2E8F0] text-[#64748B] font-mono">
                    <th className="w-10 px-2 py-1.5 text-center border-r border-[#E2E8F0] font-medium">
                      #
                    </th>
                    {displayFields.map((field, idx) => (
                      <th
                        key={`col-${field.id}`}
                        className="px-3 py-1.5 text-left border-r border-[#E2E8F0] font-medium min-w-[140px]"
                      >
                        {columnIndexToLetter(idx)}
                      </th>
                    ))}
                    <th className="px-3 py-1.5 text-left border-r border-[#E2E8F0] font-medium min-w-[160px]">
                      {columnIndexToLetter(displayFields.length)}
                    </th>
                    <th className="w-20 px-2 py-1.5 text-center font-medium" />
                  </tr>
                  {/* Sortable Header labels */}
                  <tr className="bg-[#F8FAFC] border-b border-[#CBD5E1] text-[#0F172A]">
                    <th className="w-10 px-2 py-2.5 text-center border-r border-[#E2E8F0] font-semibold">
                      1
                    </th>
                    {displayFields.map((field) => {
                      const isSorted = sortCol === field.key;
                      const isNum = field.type === "currency" || field.type === "number";
                      return (
                        <th
                          key={field.id}
                          className={`p-0 border-r border-[#E2E8F0] font-semibold whitespace-nowrap ${
                            isNum ? "text-right" : "text-left"
                          }`}
                        >
                          <button
                            type="button"
                            onClick={() => toggleSort(field.key)}
                            title={`Sort rows by ${field.label} (click again to reverse or clear sort)`}
                            className={`w-full px-3 py-2.5 flex items-center gap-1 hover:bg-[#F1F5F9] transition-colors ${
                              isNum ? "justify-end" : "justify-between"
                            }`}
                          >
                            <span>{field.label}</span>
                            {isSorted &&
                              (sortDir === "asc" ? (
                                <ArrowUp className="w-3 h-3 text-[#0C6B41] shrink-0" />
                              ) : (
                                <ArrowDown className="w-3 h-3 text-[#0C6B41] shrink-0" />
                              ))}
                          </button>
                        </th>
                      );
                    })}
                    <th className="p-0 border-r border-[#E2E8F0] font-semibold whitespace-nowrap text-left">
                      <button
                        type="button"
                        onClick={() => toggleSort("__source")}
                        title="Sort rows alphabetically by the source PDF filename"
                        className="w-full px-3 py-2.5 flex items-center justify-between gap-1 hover:bg-[#F1F5F9] transition-colors"
                      >
                        <span>Source PDF</span>
                        {sortCol === "__source" &&
                          (sortDir === "asc" ? (
                            <ArrowUp className="w-3 h-3 text-[#0C6B41] shrink-0" />
                          ) : (
                            <ArrowDown className="w-3 h-3 text-[#0C6B41] shrink-0" />
                          ))}
                      </button>
                    </th>
                    <th className="w-20 px-2 py-2.5 text-center font-semibold">
                      Actions
                    </th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#F1F5F9]">
                  {pagedRows.map((row, rIdx) => (
                    <MasterSheetRowItem
                      key={row.id}
                      row={row}
                      rowNum={pageIdx * PAGE_SIZE + rIdx + 2}
                      isDup={duplicateRowIds.has(row.id)}
                      fields={displayFields}
                      editingFieldKey={editingCell?.rowId === row.id ? editingCell.fieldKey : null}
                      onStartEdit={handleStartEditCell}
                      onStopEdit={handleStopEditCell}
                      onCellChange={handleRowCellChange}
                      onDuplicate={handleRowDuplicate}
                      onDelete={handleRowDelete}
                    />
                  ))}
                </tbody>
                {/* Live summary row matching Excel formula export */}
                <tfoot>
                  <tr className="bg-[#F8FAFC] border-t border-[#CBD5E1] font-semibold text-[#0F172A] h-[38px]">
                    <td className="px-2 text-center font-mono text-[#64748B] border-r border-[#E2E8F0]">
                      Σ
                    </td>
                    {displayFields.map((field, idx) => {
                      const hasTotal = field.key in numericTotals;
                      return (
                        <td
                          key={`sum-${field.id}`}
                          className={`px-3 border-r border-[#F1F5F9] font-mono tabular-nums ${
                            hasTotal ? "text-right text-[#0C6B41]" : "text-left text-[#475569]"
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
                    <td className="px-3 text-[11px] font-normal text-[#64748B] border-r border-[#F1F5F9]">
                      Exported with SUM() formulas
                    </td>
                    <td />
                  </tr>
                </tfoot>
              </table>
            </div>

            <div className="px-4 py-2.5 border-t border-[#E2E8F0] bg-[#F8FAFC] flex flex-wrap items-center justify-between gap-2 text-xs text-[#64748B]">
              <span>
                Click any header to sort · Click any cell to edit ·
                {duplicateRowIds.size > 0 && (
                  <span className="text-[#B45309] font-medium ml-1">
                    {duplicateRowIds.size} duplicate {duplicateRowIds.size === 1 ? "row" : "rows"} highlighted
                  </span>
                )}
                {duplicateRowIds.size === 0 && " Saved locally on this PC"}
              </span>
              <div className="flex flex-wrap items-center gap-3">
                {totalPages > 1 && (
                  <div className="inline-flex items-center gap-1.5 text-[11px] font-mono text-[#334155]">
                    <button
                      type="button"
                      onClick={() => setPageIdx((p) => Math.max(0, p - 1))}
                      disabled={pageIdx === 0}
                      title="Show previous 25 rows"
                      className="p-1 bg-white border border-[#DCE4EC] rounded hover:bg-[#F1F5F9] disabled:opacity-40"
                    >
                      <ChevronLeft className="w-3.5 h-3.5" />
                    </button>
                    <span className="tabular-nums">
                      Page {pageIdx + 1} / {totalPages}
                    </span>
                    <button
                      type="button"
                      onClick={() => setPageIdx((p) => Math.min(totalPages - 1, p + 1))}
                      disabled={pageIdx >= totalPages - 1}
                      title="Show next 25 rows"
                      className="p-1 bg-white border border-[#DCE4EC] rounded hover:bg-[#F1F5F9] disabled:opacity-40"
                    >
                      <ChevronRight className="w-3.5 h-3.5" />
                    </button>
                  </div>
                )}
                {!confirmClear ? (
                  <button
                    type="button"
                    onClick={() => setConfirmClear(true)}
                    title="Remove all customer rows from this Master Sheet register (asks for confirmation first)"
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
                      title="Permanently delete all rows currently stored in this Master Sheet register"
                      className="px-2.5 py-0.5 text-white bg-[#DC2626] rounded-md font-medium"
                    >
                      Confirm
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmClear(false)}
                      title="Cancel and keep all Master Sheet rows untouched"
                      className="px-2.5 py-0.5 text-[#334155] border border-[#CBD5E1] bg-white rounded-md"
                    >
                      Cancel
                    </button>
                  </div>
                )}
              </div>
            </div>
          </div>
        )
      ) : (
        /* Raw Text Log Tab */
        <div className="bg-white border border-[#E2E8F0] rounded-xl overflow-hidden">
          {rawLogs.length === 0 ? (
            <div className="px-8 py-12 text-center text-xs text-[#64748B]">
              No raw PDF text logs yet. Logs are recorded automatically when you extract PDFs.
            </div>
          ) : (
            <div className="divide-y divide-[#F1F5F9]">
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
                  <pre className="text-[11px] font-mono text-[#475569] bg-[#F8FAFC] border border-[#E2E8F0] rounded-lg p-3 overflow-x-auto max-h-36 whitespace-pre-wrap">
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
