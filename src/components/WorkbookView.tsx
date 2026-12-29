import React, { useCallback, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  Check,
  ChevronDown,
  ChevronUp,
  Download,
  FileSpreadsheet,
  Lock,
  Pencil,
  RefreshCw,
  Search,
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
    downloadWorkbook?: boolean;
    navigateToPreview?: boolean;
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

interface WorkbookColumnRowProps {
  rowUid: string;
  col: WorkbookProfile["sheets"][number]["columns"][number];
  mappedLabel: string;
  isEditing: boolean;
  liveVal: string;
  isChecked: boolean;
  fields: SheetTemplate["fields"];
  onStartEdit: (uid: string) => void;
  onStopEdit: () => void;
  onChangeMapping: (uid: string, nextKey: string) => void;
}

const WorkbookColumnRow: React.FC<WorkbookColumnRowProps> = React.memo(
  ({
    rowUid,
    col,
    mappedLabel,
    isEditing,
    liveVal,
    isChecked,
    fields,
    onStartEdit,
    onStopEdit,
    onChangeMapping,
  }) => (
    <tr className="hover:bg-[#FAFBFD]">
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
        ) : isEditing ? (
          <select
            autoFocus
            value={col.mappedFieldKey}
            onBlur={onStopEdit}
            onChange={(e) => {
              onChangeMapping(rowUid, e.target.value);
              onStopEdit();
            }}
            aria-label={`Map column ${col.header}`}
            className="w-full max-w-[240px] px-2 py-1 text-xs border border-[#0C6B41] bg-white rounded-md focus:outline-none"
          >
            <option value="">— Skip column —</option>
            {fields.map((f) => (
              <option key={f.key} value={f.key}>
                {f.label}
              </option>
            ))}
          </select>
        ) : (
          <button
            type="button"
            onClick={() => onStartEdit(rowUid)}
            title={`Click to change which PDF field fills Excel column "${col.header}"`}
            className={`w-full max-w-[240px] px-2.5 py-1 text-left text-xs border rounded-md flex items-center justify-between gap-2 transition-colors ${
              col.mappedFieldKey
                ? "border-[#CBEAD9] bg-[#F7FEF9] text-[#0F172A] hover:border-[#0C6B41]"
                : "border-[#E2E8F0] bg-white text-[#64748B] hover:border-[#CBD5E1]"
            }`}
          >
            <span className="truncate">{mappedLabel || "— Skip column —"}</span>
            <Pencil className="w-3 h-3 text-[#94A3B8] shrink-0" aria-hidden="true" />
          </button>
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
          <span dir="auto" className="text-[#0C6B41]">
            {liveVal}
          </span>
        ) : (
          <span className="text-[#94A3B8]">(blank)</span>
        )}
      </td>
    </tr>
  )
);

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
  const [activeTab, setActiveTab] = useState<"mapping" | "forms" | "history">("mapping");
  const [editingColUid, setEditingColUid] = useState<string | null>(null);
  const [colQuery, setColQuery] = useState("");

  const masterSheet = useMemo(
    () => activeProfile?.sheets.find((s) => s.name === activeProfile.masterSheetName) || null,
    [activeProfile]
  );

  const otherSheets = useMemo(
    () => activeProfile?.sheets.filter((s) => s.name !== activeProfile.masterSheetName) || [],
    [activeProfile]
  );

  const fieldLabelMap = useMemo(() => {
    const map = new Map<string, string>();
    for (const f of template.fields) map.set(f.key, f.label);
    return map;
  }, [template.fields]);

  const filteredMasterColumns = useMemo(() => {
    if (!masterSheet) return [];
    const q = colQuery.trim().toLowerCase();
    if (!q) return masterSheet.columns;
    return masterSheet.columns.filter(
      (c) =>
        c.header.toLowerCase().includes(q) ||
        c.letter.toLowerCase().includes(q) ||
        (c.valueCellAddress || "").toLowerCase().includes(q) ||
        (fieldLabelMap.get(c.mappedFieldKey) || "").toLowerCase().includes(q)
    );
  }, [masterSheet, colQuery, fieldLabelMap]);

  const mappedColumnsCount = masterSheet
    ? masterSheet.columns.filter((c) => Boolean(c.mappedFieldKey) && !c.isFormulaColumn).length
    : 0;

  const readyToFillCount = useMemo(() => {
    if (!masterSheet || !currentExtraction) return 0;
    const rv = currentExtraction.rowValues;
    return masterSheet.columns.filter((c) => {
      if (c.isFormulaColumn) return false;
      const key = c.mappedFieldKey;
      if (!key) return false;
      const isChecked =
        selectedFieldKeys.has(key) ||
        ((key === "branch_code" || key === "branch_name") && selectedFieldKeys.has("branch")) ||
        ((key === "present_address_1" || key === "present_address_2") &&
          selectedFieldKeys.has("present_address"));
      if (!isChecked) return false;
      if ((rv[key] ?? "").trim()) return true;
      if ((key === "branch_code" || key === "branch_name") && (rv.branch ?? "").trim()) return true;
      if (
        (key === "present_address_1" || key === "present_address_2") &&
        ((rv.present_address ?? "").trim() || (rv.permanent_address ?? "").trim())
      ) {
        return true;
      }
      return false;
    }).length;
  }, [masterSheet, currentExtraction, selectedFieldKeys]);

  const getColumnRowUid = (col: { valueCellAddress?: string; letter: string; index: number; header: string }) =>
    col.valueCellAddress || `${col.letter}-${col.index}-${col.header}`;

  const mappingDepsRef = useRef({ activeProfile, masterSheet, onUpdateProfile });
  mappingDepsRef.current = { activeProfile, masterSheet, onUpdateProfile };

  const handleUpdateColumnMapping = useCallback((colUid: string, nextFieldKey: string) => {
    const { activeProfile: prof, masterSheet: ms, onUpdateProfile: onUpd } = mappingDepsRef.current;
    if (!prof || !ms) return;
    onUpd({
      ...prof,
      sheets: prof.sheets.map((s) =>
        s.name !== ms.name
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
  }, []);

  const handleStopEditCol = useCallback(() => setEditingColUid(null), []);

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
        className={`sb-surface transition-all ${
          isDragging ? "!border-[#0C6B41] !bg-[#EFF9F4] ring-2 ring-[#0C6B41]/20" : ""
        }`}
      >
        <div className="px-5 py-3.5 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex items-center gap-3.5 min-w-0">
            <div className="w-10 h-10 rounded-xl bg-gradient-to-b from-[#EFF9F4] to-[#E1F3EA] border border-[#CBE7D8] text-[#0C6B41] flex items-center justify-center shrink-0">
              <FileSpreadsheet className="w-5 h-5" aria-hidden="true" />
            </div>
            <div className="min-w-0">
              <h2 className="text-[15px] font-semibold text-[#0F172A]">
                Excel Forms Workbook (.xlsx)
              </h2>
              <p className="text-xs text-[#64748B]">
                Only Master Data is updated inside the working copy · Every form sheet stays locked read-only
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
                  className="sb-select max-w-[220px]"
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
                    title={`Delete saved workbook "${activeProfile.fileName}" from app memory (your original .xlsx file on disk is untouched)`}
                    aria-label="Delete saved workbook"
                    className="sb-icon-btn sb-icon-btn-danger"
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
              title="Load a multi-sheet .xlsx workbook into the app's offline working copy. Form sheets stay locked read-only while Master Data columns are analyzed for filling."
              className="sb-btn-primary"
            >
              <Upload className="w-3.5 h-3.5" aria-hidden="true" />
              <span>{isStudying ? "Studying..." : "Add .xlsx file"}</span>
            </button>
            {activeProfile && onGoToForms && (
              <button
                type="button"
                onClick={onGoToForms}
                title="Open Forms & PDF Preview to inspect filled banking forms, pick an account packet preset, print, or export PDFs and packets."
                className="sb-btn-soft sb-btn-compact"
              >
                <span>Preview forms &amp; PDF</span>
              </button>
            )}
            {onClearAllData && (profiles.length > 0 || confirmClearAll) && (
              <>
                <span className="sb-divider hidden sm:inline-block" aria-hidden="true" />
                {confirmClearAll ? (
                  <div className="inline-flex items-center gap-1.5 px-2 py-1 bg-[#FEF2F2] border border-[#FECACA] rounded-lg">
                    <span className="text-[11px] font-medium text-[#991B1B]">Clear all?</span>
                    <button
                      type="button"
                      onClick={() => {
                        setConfirmClearAll(false);
                        onClearAllData();
                      }}
                      title="Confirm deleting all saved workbooks, Master Sheet rows, and history stored inside this app (your original files on disk are safe)."
                      className="px-2 py-0.5 text-[11px] font-semibold text-white bg-[#DC2626] rounded-md hover:bg-[#B91C1C] cursor-pointer"
                    >
                      Yes
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmClearAll(false)}
                      title="Cancel clearing and keep all saved workbooks and extracted data intact."
                      className="px-1.5 py-0.5 text-[11px] text-[#64748B] hover:text-[#0F172A] cursor-pointer"
                    >
                      Cancel
                    </button>
                  </div>
                ) : (
                  <button
                    type="button"
                    onClick={() => setConfirmClearAll(true)}
                    title="Remove all saved workbooks, rows, and history to start completely fresh"
                    className="sb-btn-danger sb-btn-compact"
                  >
                    <span>Clear all</span>
                  </button>
                )}
              </>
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
        <div className="flex items-center gap-2 px-4 py-2.5 text-xs text-[#14532D] bg-[#F0FDF4] border border-[#CBEAD9] rounded-md">
          <Check className="w-4 h-4 shrink-0" aria-hidden="true" />
          <span>{lastNotice}</span>
        </div>
      )}

      {/* Clean 3-Step Empty State */}
      {!activeProfile && (
        <div className="sb-surface px-8 py-14">
          <div className="max-w-2xl mx-auto text-center">
            <div className="w-12 h-12 mx-auto rounded-xl bg-gradient-to-b from-[#EFF9F4] to-[#E1F3EA] border border-[#CBE7D8] text-[#0C6B41] flex items-center justify-center">
              <ShieldCheck className="w-6 h-6" aria-hidden="true" />
            </div>
            <h3 className="mt-4 text-lg font-semibold text-[#0F172A]">
              Keep every Excel form and print layout intact
            </h3>
            <p className="mt-2 text-sm text-[#64748B] leading-relaxed">
              Upload your multi-sheet <span className="font-mono text-[#0F172A]">.xlsx</span> workbook once. SheetBridge keeps a safe working copy offline, protects formulas and form sheets, and writes only to Master Data.
            </p>
            <div className="mt-6 flex flex-wrap items-center justify-center gap-2.5">
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                title="Browse your computer for a multi-sheet .xlsx workbook containing your Master Data sheet and any linked form sheets."
                className="sb-btn-primary sb-btn-primary-lg"
              >
                <Upload className="w-4 h-4" />
                <span>Choose .xlsx workbook</span>
              </button>
            </div>
          </div>

          <div className="mt-10 pt-8 border-t border-[#EEF2F6] max-w-3xl mx-auto grid grid-cols-1 sm:grid-cols-3 gap-6 text-left">
            <div>
              <p className="text-xs font-semibold text-[#0C6B41] tabular-nums">01</p>
              <h4 className="mt-1 text-sm font-semibold text-[#0F172A]">Upload workbook</h4>
              <p className="mt-1 text-xs text-[#64748B] leading-relaxed">
                Supports single-column forms, wide multi-column sheets, and 45+ column registers.
              </p>
            </div>
            <div>
              <p className="text-xs font-semibold text-[#0C6B41] tabular-nums">02</p>
              <h4 className="mt-1 text-sm font-semibold text-[#0F172A]">Map &amp; audit</h4>
              <p className="mt-1 text-xs text-[#64748B] leading-relaxed">
                Match Excel headers to PDF fields automatically and verify with Audit Fill.
              </p>
            </div>
            <div>
              <p className="text-xs font-semibold text-[#0C6B41] tabular-nums">03</p>
              <h4 className="mt-1 text-sm font-semibold text-[#0F172A]">Fill safely</h4>
              <p className="mt-1 text-xs text-[#64748B] leading-relaxed">
                Downloads always save as a separate <span className="font-mono">_Output.xlsx</span> file.
              </p>
            </div>
          </div>
        </div>
      )}

      {/* Studied Workbook Workspace */}
      {activeProfile && masterSheet && (
        <div className="space-y-4">
          {/* Calm Summary Metric Strip */}
          <div className="sb-surface overflow-hidden">
            <div className="grid grid-cols-2 lg:grid-cols-4 divide-y lg:divide-y-0 lg:divide-x divide-[#EBF0F5]">
              <div className="px-5 py-3.5">
                <p className="text-[11px] font-medium text-[#64748B]">Total sheets</p>
                <p className="mt-0.5 text-xl font-semibold text-[#0F172A] tabular-nums">
                  {activeProfile.sheets.length}
                </p>
              </div>
              <div className="px-5 py-3.5">
                <p className="text-[11px] font-medium text-[#64748B]">Mapped columns</p>
                <p className="mt-0.5 text-xl font-semibold text-[#0C6B41] tabular-nums">
                  {mappedColumnsCount}
                  <span className="text-sm font-normal text-[#94A3B8]"> / {masterSheet.columns.length}</span>
                </p>
              </div>
              <div className="px-5 py-3.5">
                <p className="text-[11px] font-medium text-[#64748B]">Read-only forms</p>
                <p className="mt-0.5 text-xl font-semibold text-[#0F172A] tabular-nums">
                  {otherSheets.length}
                </p>
              </div>
              <div className="px-5 py-3.5">
                <p className="text-[11px] font-medium text-[#64748B]">Ready from PDF</p>
                <p className="mt-0.5 text-xl font-semibold text-[#0F172A] tabular-nums">
                  {currentExtraction ? readyToFillCount : "—"}
                </p>
              </div>
            </div>

            <div className="px-5 py-3 border-t border-[#EBF0F5] bg-[#F8FAFC] flex flex-col xl:flex-row xl:items-center justify-between gap-3">
              <div className="text-xs text-[#475569] min-w-0 truncate">
                <span className="font-semibold text-[#0F172A]">{activeProfile.fileName}</span>
                <span className="mx-1.5 text-[#CBD5E1]" aria-hidden="true">·</span>
                <span>
                  {currentExtraction
                    ? `Writes only to "${masterSheet.name}" (${readyToFillCount} checked fields)`
                    : `Stored in ${activeProfile.workingCopyStorage === "desktop-vault" ? "app folder" : "offline vault"} · Original never modified`}
                </span>
              </div>

              <div className="flex flex-wrap items-center gap-2 shrink-0">
                <select
                  value={fillMode}
                  onChange={(e) => setFillMode(e.target.value as "auto" | "append")}
                  aria-label="Row fill mode"
                  className="sb-select"
                >
                  <option value="auto">Update match, else append</option>
                  <option value="append">Always append new row</option>
                </select>

                <button
                  type="button"
                  onClick={() => setKeepUpdatingWorkbook((v) => !v)}
                  aria-pressed={keepUpdatingWorkbook}
                  title="Keep this filled working copy active so the next PDF adds another row to the same file."
                  className="sb-toggle"
                >
                  {keepUpdatingWorkbook && <Check className="w-3 h-3" aria-hidden="true" />}
                  <span>Keep for next PDF</span>
                </button>

                {canNativeExcelExport && (
                  <button
                    type="button"
                    onClick={() => setAutoExportExcelPdf((v) => !v)}
                    aria-pressed={autoExportExcelPdf}
                    title="After filling Master Data, silently run Microsoft Excel to export form sheets as PDF."
                    className="sb-toggle"
                  >
                    {autoExportExcelPdf && <Check className="w-3 h-3" aria-hidden="true" />}
                    <span>Auto-export PDF</span>
                  </button>
                )}

                <span className="sb-divider hidden sm:inline-block" aria-hidden="true" />

                {!currentExtraction ? (
                  <button
                    type="button"
                    onClick={onGoToExtract}
                    title="Jump to Extract PDF so you can load a customer PDF and extract fields to fill into this workbook."
                    className="sb-btn-primary"
                  >
                    <span>Open Extract PDF</span>
                  </button>
                ) : (
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={() =>
                        onFillAndDownload({
                          mode: fillMode,
                          keepUpdatingWorkbook,
                          autoExportExcelPdf,
                          downloadWorkbook: true,
                          navigateToPreview: false,
                        })
                      }
                      disabled={isFilling || readyToFillCount === 0}
                      title="Fill checked fields and immediately download a separate _Output.xlsx copy."
                      className="sb-btn-secondary sb-btn-compact"
                    >
                      <Download className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                      <span>Export Filled .xlsx</span>
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        onFillAndDownload({
                          mode: fillMode,
                          keepUpdatingWorkbook,
                          autoExportExcelPdf,
                          downloadWorkbook: false,
                          navigateToPreview: true,
                        })
                      }
                      disabled={isFilling || readyToFillCount === 0}
                      title="Fill checked PDF fields into your saved Data sheet (keeps unchecked Excel cells intact, no .xlsx download) and open Forms Preview."
                      className="sb-btn-primary"
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
                      <span>{isFilling ? "Filling..." : "Fill Sheet → Preview"}</span>
                    </button>
                  </div>
                )}
              </div>
            </div>
          </div>

          {!workbookAuditResult && onAuditWorkbook && (
            <div className="bg-white border border-[#E2E8F0] rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex items-center gap-2 text-[#475569] min-w-0">
                <Sparkles className="w-3.5 h-3.5 text-[#0C6B41] shrink-0" aria-hidden="true" />
                <span className="font-semibold text-[#0F172A]">Mini Brain Excel &amp; Form Audit</span>
                <span className="text-[#64748B]">
                  {currentExtraction
                    ? "· Not audited yet — click Audit Fill to check mapped cells & form roles."
                    : "· Upload and extract a PDF to run Audit Fill."}
                </span>
              </div>
              <button
                type="button"
                onClick={onAuditWorkbook}
                disabled={isStudying || isAiMapping || !currentExtraction}
                className="px-2.5 py-1 text-[11px] font-medium text-[#0C6B41] bg-[#EDF7F2] border border-[#CBEAD9] rounded hover:bg-[#D1FAE5] disabled:opacity-45 whitespace-nowrap"
              >
                Audit Fill
              </button>
            </div>
          )}

          {workbookAuditResult && (
            <div className="bg-white border border-[#CBD5E1] rounded-lg p-4 space-y-2.5">
              <div className="flex flex-wrap items-start justify-between gap-2">
                <div className="flex items-start gap-2 min-w-0">
                  <Sparkles className="w-4 h-4 text-[#0C6B41] mt-0.5 shrink-0" aria-hidden="true" />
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
                        <span className="text-[#0C6B41] font-medium">
                          · {blockedMappingsCount} learned rule{blockedMappingsCount === 1 ? "" : "s"} active
                        </span>
                      )}
                    </div>
                    <p className="text-xs text-[#475569] mt-0.5">
                      {workbookAuditResult.verdict}
                    </p>
                    {workbookAuditResult.humanNarrative && (
                      <p className="mt-1.5 text-[11px] font-medium text-[#0C6B41] bg-[#EFF7F3] border border-[#CBE7D8] rounded px-2 py-1 leading-snug">
                        {workbookAuditResult.humanNarrative}
                      </p>
                    )}
                  </div>
                </div>
                {onDismissAudit && (
                  <button
                    type="button"
                    onClick={onDismissAudit}
                    title="Close this Mini Brain audit summary. You can run Audit Fill again anytime."
                    aria-label="Dismiss Excel audit"
                    className="p-1 text-[#64748B] hover:text-[#0F172A] rounded"
                  >
                    <X className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                )}
              </div>

              {workbookAuditResult.findings.length === 0 && (
                <div className="border-t border-[#ECEFF4] pt-2 text-xs text-[#0C6B41] font-medium">
                  Audit passed — 0 issues found across checked fields.
                </div>
              )}

              {workbookAuditResult.findings.length > 0 && (
                <div className="divide-y divide-[#ECEFF4] border-t border-[#ECEFF4] pt-1 max-h-[240px] overflow-auto">
                  {workbookAuditResult.findings.map((f) => {
                    const sevColor =
                      f.severity === "error"
                        ? "text-[#B91C1C]"
                        : f.severity === "warning"
                        ? "text-[#B45309]"
                        : "text-[#0C6B41]";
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
                              title="Blank out this suspicious value so it will not be written into your Excel sheet."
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
                              title="Remember that this Excel column should NOT receive this PDF field, preventing the same mistake in future workbooks."
                              className="px-2.5 py-1 text-[11px] font-medium text-[#0C6B41] bg-[#EDF7F2] border border-[#CBEAD9] rounded hover:bg-[#D1FAE5] whitespace-nowrap"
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

          {/* Clean Full-Width Tabbed Workspace */}
          <div className="sb-surface overflow-hidden">
            <div className="px-4 py-2.5 border-b border-[#EBF0F5] flex flex-wrap items-center justify-between gap-3">
              <div className="sb-seg" role="tablist" aria-label="Workbook views">
                {(
                  [
                    { id: "mapping", label: `Column Mapping (${masterSheet.columns.length})`, tip: "Map each Master Data column to its matching PDF field and verify live preview values." },
                    { id: "forms", label: `Read-Only Forms (${otherSheets.length})`, tip: "Inspect protected form sheets and detected labels without changing their layout." },
                    { id: "history", label: `Recent Fills (${activeProfile.fillHistory.length})`, tip: "Review recent PDF rows written into this workbook or remove the saved profile." },
                  ] as const
                ).map((t) => (
                  <button
                    key={t.id}
                    type="button"
                    role="tab"
                    aria-selected={activeTab === t.id}
                    data-active={activeTab === t.id ? "true" : "false"}
                    title={t.tip}
                    onClick={() => setActiveTab(t.id)}
                    className="sb-seg-btn"
                  >
                    {t.label}
                  </button>
                ))}
              </div>
            </div>

            {/* Tab 1: Column Mapping */}
            {activeTab === "mapping" && (
            <div>
              <div className="px-5 py-3 border-b border-[#EBF0F5] bg-[#F8FAFC] flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap items-center gap-2.5 min-w-0">
                  <label className="sb-toolbar-label">Master Sheet</label>
                  <select
                    value={activeProfile.masterSheetName}
                    onChange={(e) => onChangeMasterSheet(e.target.value)}
                    title="Select which Excel tab holds your customer Master Data labels and rows"
                    className="sb-select !font-semibold"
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
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-[#64748B] absolute left-2.5 top-1/2 -translate-y-1/2" aria-hidden="true" />
                    <input
                      type="text"
                      value={colQuery}
                      onChange={(e) => setColQuery(e.target.value)}
                      placeholder="Filter columns..."
                      className="w-40 h-7.5 pl-8 pr-2.5 text-xs bg-white border border-[#DCE4EC] rounded-lg focus:outline-none focus:border-[#0C6B41]"
                    />
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <label className="inline-flex items-center gap-1.5 text-[11px] text-[#475569]">
                    <span className="sb-toolbar-label">Match by</span>
                    <select
                      value={activeProfile.matchKeyColumn}
                      onChange={(e) =>
                        onUpdateProfile({ ...activeProfile, matchKeyColumn: e.target.value })
                      }
                      title="Choose which column uniquely identifies an existing customer row when updating instead of appending"
                      className="sb-select !h-[1.85rem] !text-[11px]"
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

                  <span className="sb-divider hidden sm:inline-block" aria-hidden="true" />

                  <div className="sb-btn-group">
                    <button
                      type="button"
                      onClick={onAiMapColumns}
                      disabled={isAiMapping || isStudying}
                      title="Use embedded offline Mini AI to match abbreviations, Urdu headers, and sample cell values"
                    >
                      <Sparkles className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                      <span>{isAiMapping ? "Studying..." : "AI Study Columns"}</span>
                    </button>

                    {onAuditWorkbook && (
                      <button
                        type="button"
                        onClick={onAuditWorkbook}
                        disabled={isStudying || isAiMapping || !currentExtraction}
                        title="Check mapped Excel columns, value types, and linked form sheets for mistakes"
                        data-accent="true"
                      >
                        <ShieldCheck className="w-3.5 h-3.5" aria-hidden="true" />
                        <span>Audit Fill</span>
                      </button>
                    )}

                    <button
                      type="button"
                      onClick={onRestudyWorkbook}
                      disabled={isStudying || isAiMapping}
                      title="Re-study column headers against active PDF template"
                    >
                      <RefreshCw className="w-3.5 h-3.5 text-[#475569]" aria-hidden="true" />
                      <span>Re-study</span>
                    </button>
                  </div>
                </div>
              </div>

              <div className="overflow-x-auto max-h-[70vh]">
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
                    {filteredMasterColumns.map((col) => {
                      const rowUid = getColumnRowUid(col);
                      const liveVal =
                        col.mappedFieldKey && currentExtraction
                          ? currentExtraction.rowValues[col.mappedFieldKey] || ""
                          : "";
                      const isChecked = col.mappedFieldKey
                        ? selectedFieldKeys.has(col.mappedFieldKey)
                        : false;

                      return (
                        <WorkbookColumnRow
                          key={rowUid}
                          rowUid={rowUid}
                          col={col}
                          mappedLabel={fieldLabelMap.get(col.mappedFieldKey) || ""}
                          isEditing={editingColUid === rowUid}
                          liveVal={liveVal}
                          isChecked={isChecked}
                          fields={template.fields}
                          onStartEdit={setEditingColUid}
                          onStopEdit={handleStopEditCol}
                          onChangeMapping={handleUpdateColumnMapping}
                        />
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
            )}

            {/* Tab 2: Protected Other Sheets / Forms */}
            {activeTab === "forms" && (
              <div>
                <div className="divide-y divide-[#F1F5F9]">
                  {otherSheets.length === 0 ? (
                    <p className="p-8 text-xs text-[#64748B] text-center">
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
                              <span className="inline-flex items-center gap-1 text-[11px] font-medium text-[#0C6B41]">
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
                              title={isExpanded ? "Collapse the list of detected form labels and cells for this sheet." : "Inspect every detected label and blank cell on this read-only form sheet to verify how values line up."}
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

                <div className="px-5 py-3 border-t border-[#EEF2F6] bg-[#F6FBF8] flex items-start gap-2 text-[11px] text-[#14532D]">
                  <ShieldCheck className="w-3.5 h-3.5 shrink-0 mt-0.5 text-[#0C6B41]" aria-hidden="true" />
                  <span>
                    Form sheets are locked read-only. Only <strong>{masterSheet.name}</strong> is updated inside the app working copy, and downloads always save as a separate <code className="font-mono">_Output</code> file.
                  </span>
                </div>
              </div>
            )}

            {/* Tab 3: Recent Fills + Remove Workbook */}
            {activeTab === "history" && (
              <div className="p-5 space-y-4">
                <div className="flex items-center justify-between gap-2">
                  <p className="text-xs text-[#64748B]">
                    Log of PDFs written into this workbook working copy.
                  </p>
                  <button
                    type="button"
                    onClick={() => onDeleteProfile(activeProfile.id)}
                    title="Remove this saved workbook profile and its working copy from the app. Your original .xlsx file on disk stays safe."
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#DC2626] bg-white border border-[#FECACA] hover:bg-[#FEF2F2] rounded-lg transition-colors"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    Remove workbook
                  </button>
                </div>

                {activeProfile.fillHistory.length === 0 ? (
                  <p className="py-10 text-center text-xs text-[#94A3B8]">
                    No PDFs written into this workbook yet.
                  </p>
                ) : (
                  <div className="divide-y divide-[#F1F5F9] border border-[#EEF2F6] rounded-lg overflow-hidden">
                    {activeProfile.fillHistory.slice(0, 25).map((entry) => (
                      <div
                        key={entry.id}
                        className="px-4 py-2.5 flex items-center justify-between gap-3 text-xs hover:bg-[#F8FAFC]"
                      >
                        <span className="truncate font-medium text-[#0F172A]">{entry.pdfName}</span>
                        <span className="font-mono text-[#64748B] shrink-0 tabular-nums">
                          {entry.mode === "update" ? "Updated" : "Added"} row {entry.rowNumber} · {entry.updatedCells} cells
                        </span>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
};
