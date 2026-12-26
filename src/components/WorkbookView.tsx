import React, { useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  Check,
  ChevronDown,
  ChevronUp,
  Download,
  FileSpreadsheet,
  Lock,
  RefreshCw,
  ShieldCheck,
  Sparkles,
  Trash2,
  Upload,
  X,
} from "lucide-react";
import type {
  ExtractionResult,
  SheetTemplate,
  WorkbookAuditResult,
  WorkbookProfile,
} from "../types";

interface WorkbookViewProps {
  profiles: WorkbookProfile[];
  activeProfile: WorkbookProfile | null;
  template: SheetTemplate;
  currentExtraction: ExtractionResult | null;
  selectedFieldKeys: Set<string>;
  isStudying: boolean;
  isFilling: boolean;
  lastError: string | null;
  lastNotice: string | null;
  onSelectProfile: (id: string) => void;
  onUploadWorkbook: (file: File) => void;
  onDeleteProfile: (id: string) => void;
  onUpdateProfile: (next: WorkbookProfile) => void;
  onChangeMasterSheet: (sheetName: string) => void;
  onRestudyWorkbook: () => void;
  onFillAndDownload: (opts: {
    mode: "auto" | "append";
    keepUpdatingWorkbook: boolean;
    autoExportExcelPdf?: boolean;
  }) => void;
  onGoToExtract: () => void;
  onGoToForms?: () => void;
  isAiMapping: boolean;
  onAiMapColumns: () => void;
  canNativeExcelExport?: boolean;
  workbookAuditResult?: WorkbookAuditResult | null;
  onAuditWorkbook?: () => void;
  onDismissAudit?: () => void;
  onLearnSkipMapping?: (colHeader: string, fieldKey: string, reason: string) => void;
  onClearExtractedField?: (fieldKey: string) => void;
  blockedMappingsCount?: number;
  onClearAllData?: () => void;
}

export const WorkbookView: React.FC<WorkbookViewProps> = ({
  profiles,
  activeProfile,
  template,
  currentExtraction,
  selectedFieldKeys,
  isStudying,
  isFilling,
  lastError,
  lastNotice,
  onSelectProfile,
  onUploadWorkbook,
  onDeleteProfile,
  onUpdateProfile,
  onChangeMasterSheet,
  onRestudyWorkbook,
  onFillAndDownload,
  onGoToExtract,
  onGoToForms,
  isAiMapping,
  onAiMapColumns,
  canNativeExcelExport = false,
  workbookAuditResult = null,
  onAuditWorkbook,
  onDismissAudit,
  onLearnSkipMapping,
  onClearExtractedField,
  blockedMappingsCount = 0,
  onClearAllData,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [fillMode, setFillMode] = useState<"auto" | "append">("auto");
  const [keepUpdatingWorkbook, setKeepUpdatingWorkbook] = useState(true);
  const [autoExportExcelPdf, setAutoExportExcelPdf] = useState(false);
  const [expandedFormSheet, setExpandedFormSheet] = useState<string | null>(null);
  const [confirmClearAll, setConfirmClearAll] = useState(false);

  const masterSheet = useMemo(
    () => activeProfile?.sheets.find((s) => s.name === activeProfile.masterSheetName) || null,
    [activeProfile]
  );

  const otherSheets = useMemo(
    () => activeProfile?.sheets.filter((s) => s.name !== activeProfile.masterSheetName) || [],
    [activeProfile]
  );

  const mappedColumnsCount = masterSheet
    ? masterSheet.columns.filter((c) => Boolean(c.mappedFieldKey) && !c.isFormulaColumn).length
    : 0;

  const readyToFillCount = useMemo(() => {
    if (!masterSheet || !currentExtraction) return 0;
    return masterSheet.columns.filter((c) => {
      if (!c.mappedFieldKey || c.isFormulaColumn) return false;
      if (!selectedFieldKeys.has(c.mappedFieldKey)) return false;
      return Boolean((currentExtraction.rowValues[c.mappedFieldKey] ?? "").trim());
    }).length;
  }, [masterSheet, currentExtraction, selectedFieldKeys]);

  const getColumnRowUid = (col: { valueCellAddress?: string; letter: string; index: number; header: string }) =>
    col.valueCellAddress || `${col.letter}-${col.index}-${col.header}`;

  const handleUpdateColumnMapping = (colUid: string, nextFieldKey: string) => {
    if (!activeProfile || !masterSheet) return;
    onUpdateProfile({
      ...activeProfile,
      sheets: activeProfile.sheets.map((s) =>
        s.name !== masterSheet.name
          ? s
          : {
              ...s,
              columns: s.columns.map((c) =>
                getColumnRowUid(c) === colUid
                  ? { ...c, mappedFieldKey: nextFieldKey, confidence: nextFieldKey ? 100 : 0 }
                  : c
              ),
            }
      ),
    });
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file && file.name.toLowerCase().endsWith(".xlsx")) {
      onUploadWorkbook(file);
    }
  };

  return (
    <div className="space-y-4">
      {/* Upload / Active Workbook Selector */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setIsDragging(true);
        }}
        onDragLeave={() => setIsDragging(false)}
        onDrop={handleDrop}
        className={`bg-white border rounded-lg transition-colors ${
          isDragging ? "border-[#106C43] bg-[#F2FBF6]" : "border-[#E2E6EC]"
        }`}
      >
        <div className="px-5 py-4 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex items-center gap-3.5 min-w-0">
            <div className="w-10 h-10 rounded-md bg-[#ECFDF3] text-[#106C43] flex items-center justify-center shrink-0">
              <FileSpreadsheet className="w-5 h-5" aria-hidden="true" />
            </div>
            <div className="min-w-0">
              <h2 className="text-[15px] font-semibold text-[#0F172A]">
                Your Excel Forms Workbook (.xlsx)
              </h2>
              <p className="text-xs text-[#64748B]">
                Saves a read-only master copy inside the app data folder until replaced · Fills only Master Data so linked forms auto-update with their exact Excel print style untouched
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
              className="hidden"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) {
                  onUploadWorkbook(file);
                  e.target.value = "";
                }
              }}
            />
            {profiles.length > 0 && (
              <div className="inline-flex items-center gap-1.5">
                <select
                  value={activeProfile?.id || ""}
                  onChange={(e) => onSelectProfile(e.target.value)}
                  aria-label="Saved Excel workbook"
                  className="px-2.5 py-2 text-xs font-medium text-[#0F172A] bg-white border border-[#D4DAE3] rounded-md max-w-[220px]"
                >
                  {profiles.map((p) => (
                    <option key={p.id} value={p.id}>
                      {p.fileName}
                    </option>
                  ))}
                </select>
                {activeProfile && (
                  <button
                    type="button"
                    onClick={() => onDeleteProfile(activeProfile.id)}
                    title={`Delete saved workbook "${activeProfile.fileName}"`}
                    aria-label="Delete saved workbook"
                    className="p-2 text-[#94A3B8] hover:text-[#DC2626] hover:bg-[#FEF2F2] border border-[#D4DAE3] hover:border-[#FECACA] rounded-md transition-colors"
                  >
                    <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                )}
              </div>
            )}
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              disabled={isStudying}
              className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] transition-colors whitespace-nowrap disabled:opacity-50"
            >
              <Upload className="w-3.5 h-3.5" aria-hidden="true" />
              {isStudying ? "Studying..." : "Add .xlsx file"}
            </button>
            {activeProfile && onGoToForms && (
              <button
                type="button"
                onClick={onGoToForms}
                className="px-3.5 py-2 text-xs font-medium text-[#106C43] bg-[#F2FBF6] border border-[#BBF7D0] rounded-md hover:bg-[#DCFCE7] transition-colors whitespace-nowrap"
              >
                Preview forms &amp; PDF
              </button>
            )}
            {onClearAllData && (profiles.length > 0 || confirmClearAll) && (
              confirmClearAll ? (
                <div className="inline-flex items-center gap-1.5 px-2 py-1 bg-[#FEF2F2] border border-[#FECACA] rounded-md">
                  <span className="text-[11px] font-medium text-[#991B1B]">Clear all?</span>
                  <button
                    type="button"
                    onClick={() => {
                      setConfirmClearAll(false);
                      onClearAllData();
                    }}
                    className="px-2 py-0.5 text-[11px] font-semibold text-white bg-[#DC2626] rounded hover:bg-[#B91C1C]"
                  >
                    Yes
                  </button>
                  <button
                    type="button"
                    onClick={() => setConfirmClearAll(false)}
                    className="px-1.5 py-0.5 text-[11px] text-[#64748B] hover:text-[#0F172A]"
                  >
                    Cancel
                  </button>
                </div>
              ) : (
                <button
                  type="button"
                  onClick={() => setConfirmClearAll(true)}
                  title="Remove all saved workbooks, rows, and history to start completely fresh"
                  className="px-2.5 py-2 text-xs font-medium text-[#64748B] hover:text-[#DC2626] bg-white hover:bg-[#FEF2F2] border border-[#D4DAE3] hover:border-[#FECACA] rounded-md transition-colors whitespace-nowrap"
                >
                  Clear all
                </button>
              )
            )}
          </div>
        </div>
      </div>

      {lastError && (
        <div className="flex items-center gap-2.5 px-4 py-2.5 text-xs text-[#991B1B] bg-[#FEF2F2] border border-[#FECACA] rounded-md">
          <AlertTriangle className="w-4 h-4 shrink-0" aria-hidden="true" />
          <span>{lastError}</span>
        </div>
      )}

      {lastNotice && (
        <div className="flex items-center gap-2 px-4 py-2.5 text-xs text-[#14532D] bg-[#F0FDF4] border border-[#BBF7D0] rounded-md">
          <Check className="w-4 h-4 shrink-0" aria-hidden="true" />
          <span>{lastNotice}</span>
        </div>
      )}

      {/* Empty State */}
      {!activeProfile && (
        <div className="bg-white border border-[#E2E6EC] rounded-lg px-8 py-14 text-center">
          <div className="w-12 h-12 mx-auto rounded-md bg-[#F1F5F9] text-[#475569] flex items-center justify-center">
            <ShieldCheck className="w-6 h-6" aria-hidden="true" />
          </div>
          <h3 className="mt-4 text-lg font-semibold text-[#0F172A]">
            Keep every Excel form intact
          </h3>
          <p className="mt-2 max-w-lg mx-auto text-sm text-[#475569] leading-relaxed">
            Upload or drag &amp; drop your multi-sheet `.xlsx` workbook once. SheetBridge keeps a saved copy in its portable folder until you replace it, leaves every form sheet read-only with its exact print style intact, and only updates your Master Data columns.
          </p>
          <div className="mt-6 flex flex-wrap items-center justify-center gap-2.5">
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] transition-colors"
            >
              <Upload className="w-4 h-4" />
              Choose .xlsx workbook
            </button>
          </div>
        </div>
      )}

      {/* Studied Workbook Workspace */}
      {activeProfile && masterSheet && (
        <div className="space-y-4">
          {/* Action & Summary Strip */}
          <div className="bg-white border border-[#E2E6EC] rounded-lg px-5 py-4 flex flex-col xl:flex-row xl:items-center justify-between gap-4">
            <div className="space-y-1 min-w-0">
              <div className="flex flex-wrap items-center gap-x-3 gap-y-1">
                <span className="text-sm font-semibold text-[#0F172A] truncate">
                  {activeProfile.fileName}
                </span>
                <span className="text-xs text-[#64748B] tabular-nums">
                  {activeProfile.sheets.length} sheets
                  <span className="mx-1.5">·</span>
                  {mappedColumnsCount} of {masterSheet.columns.length} columns mapped
                  <span className="mx-1.5">·</span>
                  {otherSheets.length} read-only
                </span>
              </div>
              <p className="text-xs text-[#64748B]">
                {currentExtraction
                  ? `Writes only to "${masterSheet.name}" in app working copy (${readyToFillCount} checked fields). Original master file is never modified.`
                  : `Working copy stored in ${activeProfile.workingCopyStorage === "desktop-vault" ? "app directory" : "offline vault"}${activeProfile.originalSha256 ? ` · SHA-256 ${activeProfile.originalSha256.slice(0, 12)}` : ""}. Original master file is never modified.`}
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2 shrink-0">
              <select
                value={fillMode}
                onChange={(e) => setFillMode(e.target.value as "auto" | "append")}
                aria-label="Row fill mode"
                className="px-2.5 py-2 text-xs font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md"
              >
                <option value="auto">Update if match, else append</option>
                <option value="append">Always append new row</option>
              </select>

              <label className="inline-flex items-center gap-1.5 text-xs text-[#475569] cursor-pointer px-2 select-none">
                <input
                  type="checkbox"
                  checked={keepUpdatingWorkbook}
                  onChange={(e) => setKeepUpdatingWorkbook(e.target.checked)}
                  className="w-3.5 h-3.5 accent-[#106C43]"
                />
                <span>Keep for next PDF</span>
              </label>

              {canNativeExcelExport && (
                <label
                  className="inline-flex items-center gap-1.5 text-xs text-[#475569] cursor-pointer px-2 select-none"
                  title="After filling Master Data, silently run Microsoft Excel to export form sheets as PDF"
                >
                  <input
                    type="checkbox"
                    checked={autoExportExcelPdf}
                    onChange={(e) => setAutoExportExcelPdf(e.target.checked)}
                    className="w-3.5 h-3.5 accent-[#106C43]"
                  />
                  <span>Auto-export PDF via Excel</span>
                </label>
              )}

              {!currentExtraction ? (
                <button
                  type="button"
                  onClick={onGoToExtract}
                  className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] whitespace-nowrap"
                >
                  Open Extract PDF
                </button>
              ) : (
                <button
                  type="button"
                  onClick={() =>
                    onFillAndDownload({
                      mode: fillMode,
                      keepUpdatingWorkbook,
                      autoExportExcelPdf,
                    })
                  }
                  disabled={isFilling || readyToFillCount === 0}
                  className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] transition-colors whitespace-nowrap disabled:opacity-50"
                >
                  <Download className="w-3.5 h-3.5" aria-hidden="true" />
                  {isFilling ? "Filling..." : "Fill & Download .xlsx"}
                </button>
              )}
            </div>
          </div>

          {workbookAuditResult && (
            <div className="bg-white border border-[#CBD5E1] rounded-lg p-4 space-y-2.5">
              <div className="flex flex-wrap items-start justify-between gap-2">
                <div className="flex items-start gap-2 min-w-0">
                  <Sparkles className="w-4 h-4 text-[#106C43] mt-0.5 shrink-0" aria-hidden="true" />
                  <div className="min-w-0">
                    <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs">
                      <span className="font-semibold text-[#0F172A]">
                        Mini Brain Excel &amp; Form Audit
                      </span>
                      {workbookAuditResult.detectedPacketLabel && (
                        <span className="text-[#64748B]">
                          · Profile: {workbookAuditResult.detectedPacketLabel}
                        </span>
                      )}
                      {blockedMappingsCount > 0 && (
                        <span className="text-[#106C43] font-medium">
                          · {blockedMappingsCount} learned rule{blockedMappingsCount === 1 ? "" : "s"} active
                        </span>
                      )}
                    </div>
                    <p className="text-xs text-[#475569] mt-0.5">
                      {workbookAuditResult.verdict}
                    </p>
                  </div>
                </div>
                {onDismissAudit && (
                  <button
                    type="button"
                    onClick={onDismissAudit}
                    aria-label="Dismiss Excel audit"
                    className="p-1 text-[#64748B] hover:text-[#0F172A] rounded"
                  >
                    <X className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                )}
              </div>

              {workbookAuditResult.findings.length > 0 && (
                <div className="divide-y divide-[#ECEFF4] border-t border-[#ECEFF4] pt-1 max-h-[240px] overflow-auto">
                  {workbookAuditResult.findings.map((f) => {
                    const sevColor =
                      f.severity === "error"
                        ? "text-[#B91C1C]"
                        : f.severity === "warning"
                        ? "text-[#B45309]"
                        : "text-[#106C43]";
                    const sevLabel =
                      f.severity === "error"
                        ? "Error"
                        : f.severity === "warning"
                        ? "Review"
                        : "Info";
                    return (
                      <div
                        key={f.id}
                        className="py-2 flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs"
                      >
                        <div className="min-w-0 space-y-0.5">
                          <div className="flex flex-wrap items-center gap-1.5">
                            <span className={`font-semibold uppercase tracking-wide text-[10px] ${sevColor}`}>
                              [{sevLabel}]
                            </span>
                            <span className="font-semibold text-[#0F172A]">{f.title}</span>
                            {f.cellRef && (
                              <span className="font-mono text-[11px] text-[#64748B]">
                                ({f.cellRef})
                              </span>
                            )}
                          </div>
                          <p className="text-[11px] text-[#475569] leading-snug">{f.detail}</p>
                        </div>
                        <div className="flex items-center gap-1.5 shrink-0">
                          {f.canClearField && f.fieldKey && onClearExtractedField && (
                            <button
                              type="button"
                              onClick={() => onClearExtractedField(f.fieldKey!)}
                              className="px-2.5 py-1 text-[11px] font-medium text-[#9A3412] bg-[#FFF7ED] border border-[#FED7AA] rounded hover:bg-[#FFEDD5] whitespace-nowrap"
                            >
                              Clear value
                            </button>
                          )}
                          {f.canSkipMapping && f.colHeader && f.fieldKey && onLearnSkipMapping && (
                            <button
                              type="button"
                              onClick={() =>
                                onLearnSkipMapping(f.colHeader!, f.fieldKey!, f.title)
                              }
                              className="px-2.5 py-1 text-[11px] font-medium text-[#106C43] bg-[#ECFDF3] border border-[#BBF7D0] rounded hover:bg-[#D1FAE5] whitespace-nowrap"
                            >
                              Learn &amp; skip
                            </button>
                          )}
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}
            </div>
          )}

          <div className="grid grid-cols-1 xl:grid-cols-12 gap-5 items-start">
            {/* Master Data Sheet Column Mapping */}
            <div className="xl:col-span-8 bg-white border border-[#E2E6EC] rounded-lg overflow-hidden">
              <div className="px-4 py-3 border-b border-[#ECEFF4] flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap items-center gap-2.5 min-w-0">
                  <label className="text-xs font-medium text-[#475569]">Master Sheet:</label>
                  <select
                    value={activeProfile.masterSheetName}
                    onChange={(e) => onChangeMasterSheet(e.target.value)}
                    className="px-2.5 py-1 text-xs font-semibold text-[#0F172A] bg-white border border-[#D4DAE3] rounded-md"
                  >
                    {activeProfile.sheets.map((s) => (
                      <option key={s.name} value={s.name}>
                        {s.name} ({s.rowCount} rows)
                      </option>
                    ))}
                  </select>
                  <span className="text-[11px] text-[#64748B] tabular-nums">
                    Header row {masterSheet.headerRow}
                  </span>
                </div>

                <div className="flex items-center gap-2">
                  <label className="inline-flex items-center gap-1.5 text-[11px] text-[#475569]">
                    <span>Match by:</span>
                    <select
                      value={activeProfile.matchKeyColumn}
                      onChange={(e) =>
                        onUpdateProfile({ ...activeProfile, matchKeyColumn: e.target.value })
                      }
                      className="px-2 py-1 text-[11px] font-medium text-[#0F172A] bg-white border border-[#D4DAE3] rounded-md"
                    >
                      <option value="">None (append)</option>
                      {masterSheet.columns
                        .filter((c) => !c.isFormulaColumn)
                        .map((c) => (
                          <option key={getColumnRowUid(c)} value={c.header}>
                            {c.valueCellAddress || c.letter}: {c.header}
                          </option>
                        ))}
                    </select>
                  </label>

                  <button
                    type="button"
                    onClick={onAiMapColumns}
                    disabled={isAiMapping || isStudying}
                    title="Use embedded offline Mini AI to match abbreviations, Urdu headers, and sample cell values"
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-[#0F172A] bg-white border border-[#CBD5E1] rounded-md hover:bg-[#F8FAFC] whitespace-nowrap disabled:opacity-50"
                  >
                    <Sparkles className="w-3 h-3 text-[#106C43]" aria-hidden="true" />
                    {isAiMapping ? "Studying..." : "AI Study Columns"}
                  </button>

                  {onAuditWorkbook && (
                    <button
                      type="button"
                      onClick={onAuditWorkbook}
                      disabled={isStudying || isAiMapping || !currentExtraction}
                      title="Check mapped Excel columns, value types, and linked form sheets for mistakes"
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-[#106C43] bg-[#ECFDF3] border border-[#BBF7D0] rounded-md hover:bg-[#D1FAE5] whitespace-nowrap disabled:opacity-50"
                    >
                      <ShieldCheck className="w-3 h-3" aria-hidden="true" />
                      Audit Fill
                    </button>
                  )}

                  <button
                    type="button"
                    onClick={onRestudyWorkbook}
                    disabled={isStudying || isAiMapping}
                    title="Re-study column headers against active PDF template"
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] whitespace-nowrap disabled:opacity-50"
                  >
                    <RefreshCw className="w-3 h-3" aria-hidden="true" />
                    Re-study
                  </button>
                </div>
              </div>

              <div className="overflow-x-auto max-h-[540px]">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-[#FAFBFD] border-b border-[#ECEFF4] sticky top-0 z-10">
                    <tr>
                      <th className="py-2 px-3 font-medium text-[#64748B] w-12">Col</th>
                      <th className="py-2 px-3 font-medium text-[#64748B]">Excel Header</th>
                      <th className="py-2 px-3 font-medium text-[#64748B]">Fills From PDF Field</th>
                      <th className="py-2 px-3 font-medium text-[#64748B]">Preview</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#F1F5F9]">
                    {masterSheet.columns.map((col) => {
                      const rowUid = getColumnRowUid(col);
                      const liveVal =
                        col.mappedFieldKey && currentExtraction
                          ? currentExtraction.rowValues[col.mappedFieldKey] || ""
                          : "";
                      const isChecked = col.mappedFieldKey
                        ? selectedFieldKeys.has(col.mappedFieldKey)
                        : false;

                      return (
                        <tr key={rowUid} className="hover:bg-[#FAFBFD]">
                          <td className="py-2 px-3 font-mono text-[#64748B] whitespace-nowrap">
                            {col.valueCellAddress || col.letter}
                          </td>
                          <td className="py-2 px-3 font-medium text-[#0F172A]">
                            <div className="flex items-center gap-1.5">
                              <span dir="auto">{col.header}</span>
                              {col.isFormulaColumn && (
                                <span
                                  className="inline-flex items-center gap-0.5 text-[10px] text-[#92400E]"
                                  title="Formula column protected — will not be overwritten"
                                >
                                  <Lock className="w-3 h-3" />
                                  Formula
                                </span>
                              )}
                            </div>
                            {col.sampleValues[0] && (
                              <span className="block text-[11px] font-mono font-normal text-[#94A3B8] truncate max-w-[180px]">
                                e.g. {col.sampleValues[0]}
                              </span>
                            )}
                          </td>
                          <td className="py-2 px-3">
                            {col.isFormulaColumn ? (
                              <span className="text-[11px] text-[#94A3B8] italic">
                                Auto-calculated by Excel
                              </span>
                            ) : (
                              <select
                                value={col.mappedFieldKey}
                                onChange={(e) =>
                                  handleUpdateColumnMapping(rowUid, e.target.value)
                                }
                                className={`w-full max-w-[230px] px-2 py-1 text-xs border rounded-md ${
                                  col.mappedFieldKey
                                    ? "border-[#BBF7D0] bg-[#F7FEF9] text-[#0F172A]"
                                    : "border-[#E2E6EC] bg-white text-[#64748B]"
                                }`}
                              >
                                <option value="">— Skip column —</option>
                                {template.fields.map((f) => (
                                  <option key={f.key} value={f.key}>
                                    {f.label}
                                  </option>
                                ))}
                              </select>
                            )}
                          </td>
                          <td className="py-2 px-3 font-mono text-[11px] max-w-[200px] truncate">
                            {col.isFormulaColumn ? (
                              <span className="text-[#94A3B8]">Kept</span>
                            ) : !col.mappedFieldKey ? (
                              <span className="text-[#CBD5E1]">—</span>
                            ) : !isChecked ? (
                              <span className="text-[#94A3B8]">Unchecked</span>
                            ) : liveVal ? (
                              <span dir="auto" className="text-[#106C43]">
                                {liveVal}
                              </span>
                            ) : (
                              <span className="text-[#94A3B8]">(blank)</span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>

            {/* Protected Other Sheets / Forms Panel */}
            <div className="xl:col-span-4 space-y-4">
              <div className="bg-white border border-[#E2E6EC] rounded-lg overflow-hidden">
                <div className="px-4 py-3 border-b border-[#ECEFF4] flex items-center justify-between gap-2">
                  <div>
                    <h3 className="text-sm font-semibold text-[#0F172A]">
                      Form &amp; Other Sheets (Read-only)
                    </h3>
                    <p className="text-[11px] text-[#64748B]">
                      Read for preview &amp; PDF export — never edited or changed
                    </p>
                  </div>
                </div>

                <div className="divide-y divide-[#F1F5F9]">
                  {otherSheets.length === 0 ? (
                    <p className="p-4 text-xs text-[#64748B]">
                      Only one sheet exists in this workbook.
                    </p>
                  ) : (
                    otherSheets.map((sheet) => {
                      const isExpanded = expandedFormSheet === sheet.name;
                      const editableSlots = sheet.formSlots.filter((sl) => !sl.hasFormula);
                      return (
                        <div key={sheet.name} className="px-4 py-3 space-y-2">
                          <div className="flex items-start justify-between gap-2">
                            <div className="min-w-0">
                              <p className="text-xs font-semibold text-[#0F172A] truncate">
                                {sheet.name}
                              </p>
                              <p className="text-[11px] text-[#64748B]">
                                {sheet.linkedToMaster
                                  ? `Formula-linked (${sheet.formulaLinkCount} formulas)`
                                  : sheet.role === "form"
                                  ? `Form layout · ${editableSlots.length} detected labels`
                                  : `Sheet · ${sheet.rowCount} rows`}
                                {sheet.hasDrawings ? " · logos kept" : ""}
                              </p>
                            </div>
                            <div className="flex items-center gap-1.5 shrink-0">
                              <span className="inline-flex items-center gap-1 text-[11px] font-medium text-[#106C43]">
                                <Lock className="w-3 h-3" aria-hidden="true" />
                                Read-only
                              </span>
                              <button
                                type="button"
                                onClick={() =>
                                  onUpdateProfile({
                                    ...activeProfile,
                                    sheets: activeProfile.sheets.filter((s) => s.name !== sheet.name),
                                  })
                                }
                                title={`Remove "${sheet.name}" from app list (original .xlsx untouched — Re-study restores all)`}
                                aria-label={`Remove sheet ${sheet.name}`}
                                className="p-1 text-[#94A3B8] hover:text-[#DC2626] hover:bg-[#FEF2F2] rounded transition-colors"
                              >
                                <X className="w-3 h-3" aria-hidden="true" />
                              </button>
                            </div>
                          </div>

                          {editableSlots.length > 0 && (
                            <button
                              type="button"
                              onClick={() =>
                                setExpandedFormSheet(isExpanded ? null : sheet.name)
                              }
                              className="inline-flex items-center gap-1 text-[11px] font-medium text-[#475569] hover:text-[#0F172A]"
                            >
                              {isExpanded ? (
                                <ChevronUp className="w-3.5 h-3.5" />
                              ) : (
                                <ChevronDown className="w-3.5 h-3.5" />
                              )}
                              {isExpanded
                                ? "Hide detected form slots"
                                : `Inspect ${editableSlots.length} form slots`}
                            </button>
                          )}

                          {isExpanded && (
                            <div className="mt-2 pt-2 border-t border-[#F1F5F9] space-y-1.5 max-h-[240px] overflow-auto">
                              {editableSlots.map((slot) => (
                                <div
                                  key={slot.cellAddress}
                                  className="flex items-center justify-between gap-2 text-[11px] py-0.5"
                                >
                                  <span className="font-mono text-[#64748B] w-9 shrink-0">
                                    {slot.cellAddress}
                                  </span>
                                  <span className="truncate flex-1 text-[#334155]">
                                    {slot.labelText}
                                  </span>
                                  <span className="text-[10px] text-[#64748B] shrink-0">
                                    {template.fields.find((f) => f.key === slot.suggestedFieldKey)?.label || "Read-only"}
                                  </span>
                                </div>
                              ))}
                            </div>
                          )}
                        </div>
                      );
                    })
                  )}
                </div>

                <div className="px-4 py-2.5 border-t border-[#ECEFF4] bg-[#F7FEF9] flex items-start gap-2 text-[11px] text-[#14532D]">
                  <ShieldCheck className="w-3.5 h-3.5 shrink-0 mt-0.5 text-[#106C43]" aria-hidden="true" />
                  <span>
                    Form sheets are locked read-only. Only <strong>{masterSheet.name}</strong> is updated inside the app working copy, and downloads always save as a separate <code className="font-mono">_Output</code> file.
                  </span>
                </div>
              </div>

              {/* Fill History + Remove Workbook */}
              <div className="bg-white border border-[#E2E6EC] rounded-lg px-4 py-3 space-y-2.5">
                <div className="flex items-center justify-between">
                  <h3 className="text-xs font-semibold text-[#0F172A]">Recent fills</h3>
                  <button
                    type="button"
                    onClick={() => onDeleteProfile(activeProfile.id)}
                    className="inline-flex items-center gap-1 text-[11px] text-[#94A3B8] hover:text-[#DC2626]"
                  >
                    <Trash2 className="w-3 h-3" />
                    Remove workbook
                  </button>
                </div>

                {activeProfile.fillHistory.length === 0 ? (
                  <p className="text-[11px] text-[#94A3B8]">
                    No PDFs written into this workbook yet.
                  </p>
                ) : (
                  <div className="space-y-1.5 max-h-[160px] overflow-auto">
                    {activeProfile.fillHistory.slice(0, 8).map((entry) => (
                      <div
                        key={entry.id}
                        className="flex items-center justify-between gap-2 text-[11px] py-1 border-b border-[#F1F5F9] last:border-b-0"
                      >
                        <span className="truncate text-[#334155]">{entry.pdfName}</span>
                        <span className="font-mono text-[#64748B] shrink-0 tabular-nums">
                          {entry.mode === "update" ? "Updated" : "Added"} r.{entry.rowNumber} ({entry.updatedCells})
                        </span>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
