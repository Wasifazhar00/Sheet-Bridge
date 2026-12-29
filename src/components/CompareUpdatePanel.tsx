import React, { useMemo, useState } from "react";
import { Check, FileSpreadsheet, GitCompare, Plus, X } from "lucide-react";
import type { ExtractedFieldValue, MasterRow, RowFieldDiff, SheetTemplate } from "../types";
import { computeRowDiff } from "../utils/extractor";
import { compareExcelAndPdfValues } from "../utils/valueComparison";
import type { ExcelDataCellSnapshot } from "../utils/workbookSurgicalFill";

interface CompareUpdatePanelProps {
  template: SheetTemplate;
  existingRow?: MasterRow | null;
  matchedBy?: string;
  incomingValues: Record<string, string>;
  extractedFields?: ExtractedFieldValue[];
  sourceFileName: string;
  excelOrderedFields?: ExcelDataCellSnapshot[];
  excelMasterSheetName?: string;
  workbookName?: string | null;
  selectedFieldKeys?: Set<string>;
  onApplyExcelSelection?: (selectedKeys: Set<string>, alsoFill?: boolean) => void;
  onApplyUpdate?: (selectedKeys: string[]) => void;
  onAddAsNewRow?: () => void;
  onCancel: () => void;
}

type DiffStatus = "new" | "changed" | "same" | "blank-incoming";

interface ExcelCompareRow {
  id: string;
  fieldKey: string;
  header: string;
  cellRef: string;
  excelValue: string;
  pdfLabel: string;
  pdfValue: string;
  status: DiffStatus;
  reason: string;
}

export const CompareUpdatePanel: React.FC<CompareUpdatePanelProps> = ({
  template,
  existingRow = null,
  matchedBy = "",
  incomingValues,
  extractedFields = [],
  sourceFileName,
  excelOrderedFields = [],
  excelMasterSheetName = "Data",
  workbookName = null,
  selectedFieldKeys,
  onApplyExcelSelection,
  onApplyUpdate,
  onAddAsNewRow,
  onCancel,
}) => {
  const hasExcelMode = excelOrderedFields.length > 0 && Boolean(onApplyExcelSelection);
  const hasRowMode = Boolean(existingRow && onApplyUpdate);
  const [activeTab, setActiveTab] = useState<"excel" | "row">(
    hasExcelMode ? "excel" : "row"
  );
  const effectiveTab =
    activeTab === "excel" && !hasExcelMode
      ? "row"
      : activeTab === "row" && !hasRowMode
      ? "excel"
      : activeTab;

  // ── Mode A: Excel Data Sheet (Left: Labels | Values) vs PDF (Right: Labels | Values) ──
  const excelRows = useMemo<ExcelCompareRow[]>(() => {
    const fieldByKey = new Map(extractedFields.map((f) => [f.key, f]));
    return excelOrderedFields.map((snap, idx) => {
      const f = fieldByKey.get(snap.fieldKey);
      const pdfVal = (incomingValues[snap.fieldKey] ?? "").trim();
      const pdfLbl =
        (f?.sourceLabel || "").trim() || (pdfVal ? f?.label || snap.header : "");
      const excelVal = (snap.value ?? "").trim();
      const cmp = compareExcelAndPdfValues(snap.fieldKey, snap.header, excelVal, pdfVal);

      let status: DiffStatus = "same";
      if (!pdfVal && !excelVal) status = "same";
      else if (cmp.status === "match") status = "same";
      else if (cmp.status === "new") status = "new";
      else if (cmp.status === "pdf_blank") status = "blank-incoming";
      else status = "changed";

      return {
        id: `${snap.cellRef}-${snap.fieldKey}-${idx}`,
        fieldKey: snap.fieldKey,
        header: snap.header,
        cellRef: snap.cellRef,
        excelValue: excelVal,
        pdfLabel: pdfLbl,
        pdfValue: pdfVal,
        status,
        reason: cmp.reason,
      };
    });
  }, [excelOrderedFields, incomingValues, extractedFields]);

  const [showMatchingExcel, setShowMatchingExcel] = useState(true);
  const [excelSelected, setExcelSelected] = useState<Set<string>>(() => {
    if (selectedFieldKeys && selectedFieldKeys.size > 0) {
      return new Set(selectedFieldKeys);
    }
    const init = new Set<string>();
    for (const r of excelRows) {
      if (r.status === "new" || r.status === "changed") {
        init.add(r.fieldKey);
      }
    }
    return init;
  });

  const excelDiffCount = useMemo(
    () => excelRows.filter((r) => r.status !== "same").length,
    [excelRows]
  );
  const excelMatchedPdfCount = useMemo(
    () => excelRows.filter((r) => r.pdfValue !== "").length,
    [excelRows]
  );
  const visibleExcelRows = useMemo(
    () => (showMatchingExcel ? excelRows : excelRows.filter((r) => r.status !== "same")),
    [excelRows, showMatchingExcel]
  );

  const toggleExcelKey = (key: string) => {
    setExcelSelected((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  // ── Mode B: Saved Master Sheet Row vs PDF ──
  const diffs: RowFieldDiff[] = useMemo(
    () => (existingRow ? computeRowDiff(incomingValues, existingRow, template) : []),
    [incomingValues, existingRow, template]
  );

  const [showUnchanged, setShowUnchanged] = useState(false);
  const [rowSelectedKeys, setRowSelectedKeys] = useState<Set<string>>(() => {
    const initial = new Set<string>();
    for (const d of diffs) {
      if (d.status === "new" || d.status === "changed") {
        initial.add(d.key);
      }
    }
    return initial;
  });

  const visibleDiffs = showUnchanged
    ? diffs
    : diffs.filter((d) => d.status !== "same");
  const changedCount = diffs.filter((d) => d.status !== "same").length;

  const toggleRowKey = (key: string) => {
    setRowSelectedKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  return (
    <div className="bg-white border border-[#CBD5E1] rounded-xl overflow-hidden shadow-sm">
      {/* Header */}
      <div className="px-5 py-3.5 border-b border-[#E2E8F0] bg-[#F8FAFC] flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-start gap-3 min-w-0">
          <div className="w-8 h-8 rounded-md bg-[#EDF7F2] text-[#0C6B41] flex items-center justify-center shrink-0">
            <GitCompare className="w-4 h-4" aria-hidden="true" />
          </div>
          <div className="min-w-0">
            <h3 className="text-sm font-semibold text-[#0F172A]">
              {effectiveTab === "excel"
                ? `Compare Excel Data Sheet (${excelMasterSheetName}) vs PDF`
                : "Compare with existing Master Sheet row"}
            </h3>
            <p className="text-xs text-[#64748B] truncate">
              {effectiveTab === "excel" ? (
                <>
                  {workbookName || "Active Workbook"}
                  <span className="mx-1.5" aria-hidden="true">·</span>
                  {excelMatchedPdfCount}/{excelRows.length} Excel labels matched in PDF
                  <span className="mx-1.5" aria-hidden="true">·</span>
                  {excelDiffCount} {excelDiffCount === 1 ? "difference" : "differences"}
                </>
              ) : (
                <>
                  Matched by <strong>{matchedBy}</strong>
                  <span className="mx-1.5" aria-hidden="true">·</span>
                  {changedCount} {changedCount === 1 ? "difference" : "differences"} from {sourceFileName}
                </>
              )}
            </p>
          </div>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          {hasExcelMode && hasRowMode && (
            <div className="inline-flex items-center p-0.5 bg-[#E2E8F0]/70 rounded-lg text-[11px]">
              <button
                type="button"
                onClick={() => setActiveTab("excel")}
                title="Compare your active Excel workbook's Data Sheet labels and current cells against the PDF"
                className={`px-2.5 py-1 rounded-md font-medium transition-colors ${
                  effectiveTab === "excel"
                    ? "bg-white text-[#0C6B41] shadow-xs"
                    : "text-[#475569] hover:text-[#0F172A]"
                }`}
              >
                Excel Data Sheet ({excelRows.length})
              </button>
              <button
                type="button"
                onClick={() => setActiveTab("row")}
                title="Compare this PDF against the matching row already saved in SheetBridge's internal Master Sheet"
                className={`px-2.5 py-1 rounded-md font-medium transition-colors ${
                  effectiveTab === "row"
                    ? "bg-white text-[#0C6B41] shadow-xs"
                    : "text-[#475569] hover:text-[#0F172A]"
                }`}
              >
                Master Sheet Row
              </button>
            </div>
          )}

          <button
            type="button"
            onClick={onCancel}
            title="Close this comparison panel without changing your current selections"
            aria-label="Close comparison"
            className="p-1.5 rounded-md text-[#64748B] hover:text-[#0F172A] hover:bg-[#E2E8F0]/50"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      </div>

      {effectiveTab === "excel" ? (
        <>
          {/* Quick Selection Bar for Excel Comparison */}
          <div className="px-5 py-2.5 border-b border-[#ECEFF4] flex flex-wrap items-center justify-between gap-3 text-xs">
            <div className="flex flex-wrap items-center gap-3 text-[#475569]">
              <button
                type="button"
                onClick={() =>
                  setExcelSelected(
                    new Set(
                      excelRows
                        .filter((r) => r.pdfValue !== "" && r.status !== "same")
                        .map((r) => r.fieldKey)
                    )
                  )
                }
                title="Select every Excel label where the PDF has a new or different non-blank value"
                className="text-[#0C6B41] font-medium hover:underline"
              >
                Select all changes
              </button>
              <span aria-hidden="true" className="text-[#CBD5E1]">·</span>
              <button
                type="button"
                onClick={() =>
                  setExcelSelected(
                    new Set(
                      excelRows
                        .filter((r) => r.status === "new")
                        .map((r) => r.fieldKey)
                    )
                  )
                }
                title="Select only labels that are currently blank in Excel so existing Excel cells remain untouched"
                className="text-[#334155] font-medium hover:underline"
              >
                Fill blanks only
              </button>
              <span aria-hidden="true" className="text-[#CBD5E1]">·</span>
              <button
                type="button"
                onClick={() =>
                  setExcelSelected(
                    new Set(
                      excelRows
                        .filter((r) => r.pdfValue !== "")
                        .map((r) => r.fieldKey)
                    )
                  )
                }
                title="Select all Excel Data Sheet labels that have a matched value in the PDF"
                className="text-[#334155] font-medium hover:underline"
              >
                All PDF matched
              </button>
              <span aria-hidden="true" className="text-[#CBD5E1]">·</span>
              <button
                type="button"
                onClick={() => setExcelSelected(new Set())}
                title="Uncheck all Excel labels so every existing value in Excel stays as-is"
                className="text-[#64748B] hover:underline"
              >
                None
              </button>
            </div>

            <label
              className="inline-flex items-center gap-2 text-[#475569] cursor-pointer select-none"
              title="Toggle showing Excel labels whose current sheet value already matches the PDF"
            >
              <input
                type="checkbox"
                checked={showMatchingExcel}
                onChange={(e) => setShowMatchingExcel(e.target.checked)}
                className="w-3.5 h-3.5 accent-[#0C6B41]"
              />
              <span>Show matching ({excelRows.length - excelDiffCount})</span>
            </label>
          </div>

          {/* 4-Column Side-by-Side Table: EXCEL (Labels | Values) | PDF (Labels | Values) */}
          <div className="max-h-[400px] overflow-auto">
            {visibleExcelRows.length === 0 ? (
              <p className="px-5 py-8 text-sm text-[#64748B] text-center">
                All Excel Data Sheet labels match your PDF extracted data. Enable “Show matching” above to view all rows.
              </p>
            ) : (
              <table className="w-full min-w-[680px] border-collapse text-xs table-fixed">
                <thead className="sticky top-0 z-10">
                  <tr className="text-[11px] font-bold uppercase tracking-wider">
                    <th
                      colSpan={2}
                      className="px-3 py-2 text-left bg-[#EFF7F3] text-[#0C6B41] border-b border-r-2 border-[#CBD5E1]"
                    >
                      Excel · {excelMasterSheetName}
                    </th>
                    <th
                      colSpan={2}
                      className="px-3 py-2 text-left bg-[#F4F6F9] text-[#0F172A] border-b border-[#CBD5E1]"
                    >
                      PDF · {sourceFileName}
                    </th>
                  </tr>
                  <tr className="bg-[#FAFBFD] text-[#475569] text-[11px] font-semibold">
                    <th className="px-3 py-1.5 text-left border-b border-r border-[#CBD5E1] w-[22%]">
                      Labels
                    </th>
                    <th className="px-3 py-1.5 text-left border-b border-r-2 border-r-[#CBD5E1] border-b-[#CBD5E1] w-[24%]">
                      Values
                    </th>
                    <th className="px-3 py-1.5 text-left border-b border-r border-[#CBD5E1] w-[22%]">
                      Labels
                    </th>
                    <th className="px-3 py-1.5 text-left border-b border-[#CBD5E1] w-[32%]">
                      Values
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {visibleExcelRows.map((row) => {
                    const checked = excelSelected.has(row.fieldKey);
                    const statusLabel =
                      row.status === "new"
                        ? "New"
                        : row.status === "changed"
                        ? "Replaces"
                        : row.status === "blank-incoming"
                        ? "PDF blank"
                        : "Match";
                    const statusCls =
                      row.status === "new"
                        ? "text-[#0C6B41]"
                        : row.status === "changed"
                        ? "text-[#B45309]"
                        : row.status === "blank-incoming"
                        ? "text-[#94A3B8]"
                        : "text-[#64748B]";
                    return (
                      <tr
                        key={row.id}
                        onClick={() => toggleExcelKey(row.fieldKey)}
                        className={`cursor-pointer transition-colors ${
                          checked
                            ? "bg-[#F0F9F4]/70 hover:bg-[#E6F5EC]"
                            : "bg-white hover:bg-[#F8FAFC]"
                        }`}
                      >
                        {/* EXCEL Labels */}
                        <td className="px-3 py-2 align-middle border-b border-r border-[#E8EDF3]">
                          <div className="font-medium text-[#0F172A] break-words" title={row.header}>
                            {row.header}
                          </div>
                          <div className="text-[10.5px] font-mono text-[#0C6B41] tabular-nums mt-0.5">
                            {row.cellRef}
                          </div>
                        </td>
                        {/* EXCEL Values */}
                        <td
                          dir="auto"
                          className={`px-3 py-2 align-middle border-b border-r-2 border-r-[#CBD5E1] border-b-[#E8EDF3] font-mono break-words ${
                            checked && row.excelValue && row.pdfValue !== row.excelValue
                              ? "text-[#94A3B8] line-through"
                              : row.excelValue
                              ? "text-[#334155]"
                              : "text-[#94A3B8] font-sans"
                          }`}
                        >
                          {row.excelValue || "(blank)"}
                          {!checked && (
                            <span className="block font-sans text-[10px] font-medium text-[#0C6B41] mt-0.5">
                              Kept as-is
                            </span>
                          )}
                        </td>
                        {/* PDF Labels */}
                        <td className="px-3 py-2 align-middle border-b border-r border-[#E8EDF3]">
                          <div
                            className={
                              row.pdfLabel
                                ? "font-medium text-[#0F172A] break-words"
                                : "text-[#94A3B8] italic"
                            }
                          >
                            {row.pdfLabel || "Not in PDF"}
                          </div>
                          <div
                            title={row.reason}
                            className={`text-[10.5px] font-semibold mt-0.5 ${statusCls}`}
                          >
                            {statusLabel}
                          </div>
                        </td>
                        {/* PDF Values */}
                        <td className="px-3 py-2 align-middle border-b border-[#E8EDF3]">
                          <div className="flex items-center gap-2 min-w-0">
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={() => toggleExcelKey(row.fieldKey)}
                              onClick={(e) => e.stopPropagation()}
                              title={
                                checked
                                  ? `Checked — PDF value will overwrite ${row.cellRef}`
                                  : `Unchecked — current Excel value in ${row.cellRef} will be kept`
                              }
                              className="w-3.5 h-3.5 accent-[#0C6B41] shrink-0"
                            />
                            <span
                              dir="auto"
                              className={`font-mono break-words min-w-0 ${
                                checked && row.pdfValue
                                  ? "text-[#0C6B41] font-semibold"
                                  : row.pdfValue
                                  ? "text-[#0F172A]"
                                  : "text-[#94A3B8] font-sans"
                              }`}
                            >
                              {row.pdfValue || "(blank in PDF)"}
                            </span>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            )}
          </div>

          {/* Excel Footer Actions */}
          <div className="px-5 py-3 border-t border-[#E2E8F0] bg-[#FAFBFD] flex flex-wrap items-center justify-between gap-3">
            <span className="text-xs text-[#64748B] tabular-nums">
              {excelSelected.size} {excelSelected.size === 1 ? "label" : "labels"} checked to write · unchecked labels keep their existing Excel values
            </span>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => onApplyExcelSelection?.(excelSelected, false)}
                title="Save your checked/unchecked comparison choices and return to Step 2 review"
                className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-[#334155] bg-white border border-[#CBD5E1] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap"
              >
                <Check className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                Apply Selection
              </button>
              <button
                type="button"
                onClick={() => onApplyExcelSelection?.(excelSelected, true)}
                disabled={excelSelected.size === 0}
                title="Write only the checked fields into your Excel Data Sheet (replacing old customer data while preserving unchecked cells) and open Forms Preview"
                className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium text-white bg-[#0C6B41] rounded-md hover:bg-[#095534] transition-colors whitespace-nowrap disabled:opacity-40"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
                Apply &amp; Fill Sheet → Preview
              </button>
            </div>
          </div>
        </>
      ) : (
        <>
          {/* Quick Selection Bar (Master Sheet Row mode) */}
          <div className="px-5 py-2.5 border-b border-[#ECEFF4] flex flex-wrap items-center justify-between gap-3 text-xs">
            <div className="flex flex-wrap items-center gap-3 text-[#475569]">
              <button
                type="button"
                onClick={() =>
                  setRowSelectedKeys(
                    new Set(diffs.filter((d) => d.status !== "same").map((d) => d.key))
                  )
                }
                title="Check every field where the PDF differs from the existing Master Sheet row"
                className="text-[#0C6B41] font-medium hover:underline"
              >
                Select all changes
              </button>
              <span aria-hidden="true" className="text-[#CBD5E1]">·</span>
              <button
                type="button"
                onClick={() =>
                  setRowSelectedKeys(
                    new Set(diffs.filter((d) => d.status === "new").map((d) => d.key))
                  )
                }
                title="Check only empty cells in your existing row so previously entered values stay protected"
                className="text-[#334155] font-medium hover:underline"
              >
                Fill blanks only
              </button>
              <span aria-hidden="true" className="text-[#CBD5E1]">·</span>
              <button
                type="button"
                onClick={() => setRowSelectedKeys(new Set())}
                title="Uncheck all fields so you can hand-pick individual updates"
                className="text-[#64748B] hover:underline"
              >
                None
              </button>
            </div>

            <label
              className="inline-flex items-center gap-2 text-[#475569] cursor-pointer select-none"
              title="Show fields that already match between this PDF and your Master Sheet row"
            >
              <input
                type="checkbox"
                checked={showUnchanged}
                onChange={(e) => setShowUnchanged(e.target.checked)}
                className="w-3.5 h-3.5 accent-[#0C6B41]"
              />
              <span>Show unchanged ({diffs.length - changedCount})</span>
            </label>
          </div>

          {/* Diff Table */}
          <div className="max-h-[340px] overflow-auto">
            {visibleDiffs.length === 0 ? (
              <p className="px-5 py-8 text-sm text-[#64748B] text-center">
                All extracted fields match the existing row in your Master Sheet.
              </p>
            ) : (
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-[#FAFBFD] border-b border-[#ECEFF4] text-[#64748B] sticky top-0">
                    <th className="w-10 px-4 py-2 text-center">Use</th>
                    <th className="px-3 py-2 text-left font-medium w-44">Field</th>
                    <th className="px-3 py-2 text-left font-medium">Current in sheet</th>
                    <th className="px-3 py-2 text-left font-medium">New from PDF</th>
                    <th className="px-4 py-2 text-right font-medium w-28">Change</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#F1F5F9]">
                  {visibleDiffs.map((diff) => {
                    const isSame = diff.status === "same";
                    const checked = rowSelectedKeys.has(diff.key);
                    const statusText =
                      diff.status === "new"
                        ? "New value"
                        : diff.status === "changed"
                        ? "Changed"
                        : diff.status === "blank-incoming"
                        ? "Blank in PDF"
                        : "Same";

                    return (
                      <tr
                        key={diff.key}
                        onClick={() => !isSame && toggleRowKey(diff.key)}
                        className={`${
                          isSame
                            ? "opacity-60"
                            : checked
                            ? "bg-[#F0F9F4] cursor-pointer"
                            : "hover:bg-[#F8FAFC] cursor-pointer"
                        }`}
                      >
                        <td className="px-4 py-2 text-center">
                          <input
                            type="checkbox"
                            checked={checked}
                            disabled={isSame}
                            onChange={() => toggleRowKey(diff.key)}
                            onClick={(e) => e.stopPropagation()}
                            className="w-3.5 h-3.5 accent-[#0C6B41]"
                          />
                        </td>
                        <td className="px-3 py-2 font-medium text-[#0F172A]">
                          {diff.label}
                        </td>
                        <td
                          dir="auto"
                          className={`px-3 py-2 font-mono break-words max-w-[240px] ${
                            checked && diff.existingValue
                              ? "text-[#94A3B8] line-through"
                              : "text-[#475569]"
                          }`}
                        >
                          {diff.existingValue || "—"}
                        </td>
                        <td
                          dir="auto"
                          className={`px-3 py-2 font-mono break-words max-w-[240px] ${
                            checked && !isSame
                              ? "text-[#0C6B41] font-medium"
                              : "text-[#0F172A]"
                          }`}
                        >
                          {diff.incomingValue || "—"}
                        </td>
                        <td
                          className={`px-4 py-2 text-right whitespace-nowrap ${
                            diff.status === "new"
                              ? "text-[#0C6B41]"
                              : diff.status === "changed"
                              ? "text-[#B45309]"
                              : "text-[#64748B]"
                          }`}
                        >
                          {statusText}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            )}
          </div>

          {/* Footer Actions */}
          <div className="px-5 py-3 border-t border-[#E2E8F0] bg-[#FAFBFD] flex flex-wrap items-center justify-between gap-3">
            <span className="text-xs text-[#64748B] tabular-nums">
              {rowSelectedKeys.size} {rowSelectedKeys.size === 1 ? "field" : "fields"} selected to update
            </span>
            <div className="flex flex-wrap items-center gap-2">
              {onAddAsNewRow && (
                <button
                  type="button"
                  onClick={onAddAsNewRow}
                  title="Add this PDF as a brand-new row in your Master Sheet instead of modifying the existing row"
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-[#334155] bg-white border border-[#CBD5E1] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap"
                >
                  <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                  Save as new row
                </button>
              )}
              {onApplyUpdate && (
                <button
                  type="button"
                  onClick={() => onApplyUpdate(Array.from(rowSelectedKeys))}
                  disabled={rowSelectedKeys.size === 0}
                  title="Write only the checked fields into the existing matched Master Sheet row"
                  className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium text-white bg-[#0C6B41] rounded-md hover:bg-[#095534] transition-colors whitespace-nowrap disabled:opacity-40"
                >
                  <Check className="w-3.5 h-3.5" aria-hidden="true" />
                  Update selected fields
                </button>
              )}
            </div>
          </div>
        </>
      )}
    </div>
  );
};
