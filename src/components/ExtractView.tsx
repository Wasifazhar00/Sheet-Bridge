import React, { useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  BookmarkCheck,
  Check,
  ChevronLeft,
  ChevronRight,
  Copy,
  Crop,
  Crosshair,
  Eye,
  EyeOff,
  FileSpreadsheet,
  FileText,
  GitCompare,
  Loader2,
  MousePointerClick,
  Plus,
  Scissors,
  Search,
  ShieldCheck,
  SlidersHorizontal,
  Sparkles,
  Undo2,
  Upload,
  Wand2,
  X,
  ZoomIn,
  ZoomOut,
} from "lucide-react";
import type {
  AiAuditResult,
  AiMiniToolsConfig,
  ApplicantRole,
  CustomSynonymEntry,
  ExtractedFieldValue,
  ExtractionResult,
  FieldValidationIssue,
  FormKeyValuePair,
  JointAccountMode,
  MasterRow,
  MatchSource,
  ParsedPdfDocument,
  SavedBoxLayoutProfile,
  SavedBoxLayoutRect,
  SheetTemplate,
  WorkbookProfile,
} from "../types";
import type { ExcelDataCellSnapshot } from "../utils/workbookSurgicalFill";
import {
  ACCOUNT_PACKET_LABELS,
  type AccountCategory,
  type AccountPacketType,
  type PacketOptionalFlags,
} from "../utils/accountPacketRules";
import { findMatchingMasterRow } from "../utils/extractor";
import { recognizeCanvasOfflineOcr } from "../utils/ocrEngine";
import { renderPdfPageToCanvas } from "../utils/pdfEngine";
import {
  isPairAllowedForRule,
  validateExtractedFields,
} from "../utils/validation";
import {
  compareExcelAndPdfValues,
  isFieldRequiredForAccountType,
} from "../utils/valueComparison";
import { AiOptionsDrawer } from "./AiOptionsDrawer";
import { CompareUpdatePanel } from "./CompareUpdatePanel";
import { OfflineAiCheckPanel } from "./OfflineAiCheckPanel";
import {
  BottomResizeHandle,
  LayoutLockControls,
  usePanelLayout,
  VerticalSplitHandle,
} from "./ResizableSplit";

interface ExtractViewProps {
  templates: SheetTemplate[];
  activeTemplate: SheetTemplate;
  onSelectTemplate: (id: string) => void;
  autoDetectTemplate: boolean;
  onToggleAutoDetect: (val: boolean) => void;
  autoAppendRows: boolean;
  onToggleAutoAppend: (val: boolean) => void;
  currentPdf: ParsedPdfDocument | null;
  currentExtraction: ExtractionResult | null;
  isProcessing: boolean;
  batchNotice: string | null;
  lastError: string | null;
  onDismissError?: () => void;
  onDismissNotice?: () => void;
  rowCount: number;
  allRows: MasterRow[];
  learnedCount: number;
  onFilesSelected: (files: FileList | File[]) => void;
  onUpdateFieldValue: (
    fieldKey: string,
    value: string,
    meta?: {
      sourceLabel?: string;
      section?: string;
      occurrence?: number;
      page?: number;
      normX?: number;
      normY?: number;
      normW?: number;
      normH?: number;
      matchedLine?: string;
    }
  ) => void;
  onTeachField: (field: ExtractedFieldValue) => void;
  onTeachExcelRowMapping?: (
    fieldKey: string,
    sourceLabel: string,
    value: string,
    meta?: {
      section?: string;
      occurrence?: number;
      page?: number;
      normX?: number;
      normY?: number;
      normW?: number;
      normH?: number;
    }
  ) => void;
  onCommitCurrentRow: () => void;
  onUpdateExistingRow: (rowId: string, selectedKeys: string[]) => void;
  onOpenSheet: () => void;
  selectedFieldKeys: Set<string>;
  onChangeSelectedFieldKeys: (next: Set<string>) => void;
  lockedExcelCellRefs?: Set<string>;
  onChangeLockedExcelCellRefs?: (next: Set<string>) => void;
  excludedPdfCellRefs?: Set<string>;
  onChangeExcludedPdfCellRefs?: (next: Set<string>) => void;
  onAiFixLabelsFromForms?: () => void;
  onRemapExcelColumn?: (cellRef: string, newFieldKey: string) => void;
  activeWorkbookName?: string | null;
  workbookProfiles?: WorkbookProfile[];
  activeWorkbook?: WorkbookProfile | null;
  onSelectWorkbook?: (id: string) => void;
  onUploadWorkbook?: (file: File) => void;
  excelCurrentValues?: Record<string, ExcelDataCellSnapshot>;
  excelOrderedFields?: ExcelDataCellSnapshot[];
  onFillActiveWorkbook?: (overrideSelectedKeys?: Set<string>) => void;
  onOpenWorkbook?: () => void;
  onSplitAddressFields?: () => void;
  onSplitBranchFields?: () => void;
  isFillingWorkbook?: boolean;
  applicantRole: ApplicantRole;
  onChangeApplicantRole: (role: ApplicantRole) => void;
  isCurrentApproved: boolean;
  onApproveCurrent: () => void;
  isAiReading: boolean;
  isAiAuditing: boolean;
  aiAuditResult: AiAuditResult | null;
  onAiReadForm: () => void;
  onDeepRescueFields: () => void;
  onAiAuditRecord: () => void;
  onApplyAiSuggestion: (fieldKey: string, suggestedValue: string) => void;
  onApplyAllAiSuggestions: () => void;
  onApplyFieldSuggestion: (fieldKey: string) => void;
  onDismissFieldSuggestion: (fieldKey: string) => void;
  onNormalizeFields: () => void;
  onDismissAiAudit: () => void;
  aiConfig: AiMiniToolsConfig;
  onChangeAiConfig: (next: AiMiniToolsConfig) => void;
  customSynonyms: CustomSynonymEntry[];
  onAddCustomSynonym: (phrase: string, targetKey: string, targetLabel: string) => void;
  onDeleteCustomSynonym: (id: string) => void;
  onUndoLastLearn?: () => void;
  canUndoLearn?: boolean;
  onUndoLastFieldEdit?: () => void;
  canUndoFieldEdit?: boolean;
  excelSyncedColCount?: number;
  excelMappedKeys?: Set<string>;
  autoSelectExcelOnly?: boolean;
  onToggleAutoSelectExcelOnly?: (val: boolean) => void;
  boxLayoutProfiles?: SavedBoxLayoutProfile[];
  onSaveBoxLayoutRect?: (rect: SavedBoxLayoutRect) => void;
  onDeleteBoxLayoutProfile?: (id: string) => void;
  batchPosition?: { index: number; total: number };
  onStepBatch?: (delta: -1 | 1) => void;
  jointPacketMode: JointAccountMode;
  onChangeJointPacketMode: (mode: JointAccountMode) => void;
  packetType: AccountPacketType;
  onChangePacketType: (next: AccountPacketType) => void;
  accountCategory: AccountCategory;
  onChangeAccountCategory: (next: AccountCategory) => void;
  packetFlags: PacketOptionalFlags;
  onChangePacketFlags: (next: PacketOptionalFlags) => void;
}

const CORE_BANKING_KEYS = new Set([
  "title_of_account",
  "account_number",
  "cif_no",
  "identity_no",
  "mobile_no",
  "father_husband_name",
  "date_of_birth",
  "present_city",
  "account_type",
  "opening_date",
  "opening_officer",
  "branch",
  "vendor",
  "invoice_no",
  "invoice_date",
  "total_amount",
]);

const SOURCE_LABELS: Record<MatchSource, string> = {
  learned: "Learned",
  "mini-ai": "Mini AI",
  "smart-table": "Table AI",
  regex: "Regex",
  "anchor-inline": "Label",
  "anchor-rtl": "RTL label",
  "anchor-below": "Next line",
  heuristic: "Auto",
  manual: "Edited",
  missing: "Blank",
};

const EMPTY_FIELD_ISSUES: FieldValidationIssue[] = [];

function isPdfMatchCompatibleWithExcelRow(
  snap: ExcelDataCellSnapshot,
  field: ExtractedFieldValue
): boolean {
  // Always allow user's manual override or box-picked value on this row
  if (field.source === "manual" || field.source === "learned") return true;

  const pdfLabel = (field.sourceLabel || "").trim();
  const pdfVal = (field.value || "").trim();
  if (!pdfLabel && !pdfVal) return false;

  const effectiveRuleKey =
    (snap.expectedEntityRole === "remitter" || snap.section === "Remittance Info") &&
    !/^(remitter_|remittance_)/.test(snap.fieldKey)
      ? `remitter_${snap.fieldKey}`
      : (snap.expectedEntityRole === "funds-provider" || snap.section === "Funds Provider Info") &&
        !/^(funds_provider_|funds_from$)/.test(snap.fieldKey) &&
        !/\bsource\s+of\s+(fund|funds|income)\b/i.test(snap.header)
      ? `funds_provider_${snap.fieldKey}`
      : snap.fieldKey;

  const checkLabel = pdfLabel || field.label || snap.header;
  if (!isPairAllowedForRule(effectiveRuleKey, checkLabel, pdfVal, field.section || "", snap.header)) {
    return false;
  }

  // Also reject secondary-entity Excel rows when PDF didn't actually carry a PDF label for that entity
  const isSecondaryExcel =
    ((snap.expectedEntityRole === "remitter" ||
      snap.expectedEntityRole === "funds-provider" ||
      snap.section === "Remittance Info" ||
      snap.section === "Funds Provider Info") &&
      !/\bsource\s+of\s+(fund|funds|income)\b/i.test(snap.header)) ||
    /^(remitter_|remittance_|funds_provider_|funds_from$)/.test(snap.fieldKey);
  if (isSecondaryExcel && !pdfLabel) {
    return false;
  }

  return true;
}

interface ExtractedFieldRowProps {
  field: ExtractedFieldValue;
  excelSnapshot?: ExcelDataCellSnapshot;
  showTwoColumnExcel?: boolean;
  isPicking: boolean;
  isSelected: boolean;
  isTaught: boolean;
  isCopied: boolean;
  isHighlighted: boolean;
  isBoxPickingThis: boolean;
  fieldIssues: FieldValidationIssue[];
  onToggleSelect: (key: string) => void;
  onFocusField: (field: ExtractedFieldValue) => void;
  onChangeValue: (key: string, val: string) => void;
  onRemember: (field: ExtractedFieldValue) => void;
  onCopy: (key: string, val: string) => void;
  onHighlight: (field: ExtractedFieldValue) => void;
  onDrawBox: (field: ExtractedFieldValue) => void;
  onPickToggle: (key: string) => void;
  onApplySuggestion: (key: string) => void;
  onDismissSuggestion: (key: string) => void;
  splitActionLabel?: string;
  onSplitAction?: () => void;
  isExcelLocked?: boolean;
  onToggleExcelLock?: (cellRef: string) => void;
  isPdfExcluded?: boolean;
  onTogglePdfExclude?: (cellRef: string) => void;
  isSharedFieldKey?: boolean;
  remapOptions?: { key: string; label: string }[];
  onRemapExcelColumn?: (cellRef: string, newFieldKey: string) => void;
  pdfPairs?: FormKeyValuePair[];
  onTeachExcelRowMapping?: (
    fieldKey: string,
    sourceLabel: string,
    value: string,
    meta?: {
      section?: string;
      occurrence?: number;
      page?: number;
      normX?: number;
      normY?: number;
      normW?: number;
      normH?: number;
    }
  ) => void;
  onStartTargetedGuidedTeach?: (fieldKey: string, excelHeader?: string, cellRef?: string) => void;
}

const ExtractedFieldRow: React.FC<ExtractedFieldRowProps> = React.memo(
  ({
    field,
    excelSnapshot,
    showTwoColumnExcel = false,
    isPicking,
    isSelected,
    isTaught,
    isCopied,
    isHighlighted,
    isBoxPickingThis,
    fieldIssues,
    onToggleSelect,
    onFocusField,
    onChangeValue,
    onRemember,
    onCopy,
    onHighlight,
    onDrawBox,
    onPickToggle,
    onApplySuggestion,
    onDismissSuggestion,
    splitActionLabel,
    onSplitAction,
    isExcelLocked = false,
    onToggleExcelLock,
    isPdfExcluded = false,
    onTogglePdfExclude,
    isSharedFieldKey = false,
    remapOptions,
    onRemapExcelColumn,
    pdfPairs,
    onTeachExcelRowMapping,
    onStartTargetedGuidedTeach,
  }) => {
    const [showPicker, setShowPicker] = useState(false);
    const [pickerFilter, setPickerFilter] = useState("");
    const matchingPairs = useMemo(() => {
      if (!pdfPairs || pdfPairs.length === 0) return [];
      const q = pickerFilter.trim().toLowerCase();
      if (!q) return pdfPairs;
      return pdfPairs.filter(
        (p) =>
          p.label.toLowerCase().includes(q) ||
          (p.value && p.value.toLowerCase().includes(q))
      );
    }, [pdfPairs, pickerFilter]);

    const isEdited = field.value !== (field.originalValue ?? "");
    const hasError = fieldIssues.some((i) => i.severity === "error");
    const hasWarning = fieldIssues.some((i) => i.severity === "warning");
    const canHighlight =
      typeof field.page === "number" && typeof field.normY === "number";
    const showRemember =
      Boolean(field.sourceLabel || typeof field.normY === "number") &&
      (isEdited || field.source === "manual") &&
      !isTaught;

    const anyToolActive = isHighlighted || isBoxPickingThis || isPicking;

    const excelTrim = (excelSnapshot?.value ?? "").trim();
    const isPdfCompatible =
      !excelSnapshot || isPdfMatchCompatibleWithExcelRow(excelSnapshot, field);
    const pdfTrim = isPdfCompatible ? (field.value ?? "").trim() : "";
    const cmp = excelSnapshot
      ? compareExcelAndPdfValues(field.key, excelSnapshot.header, excelTrim, pdfTrim)
      : null;
    const sameNorm = Boolean(cmp?.isEquivalent);
    const diffMeta = cmp
      ? cmp.status === "new"
        ? { text: "New", cls: "text-[#0C6B41]" }
        : cmp.status === "match"
        ? { text: "Match", cls: "text-[#64748B]" }
        : cmp.status === "pdf_blank"
        ? { text: "PDF blank", cls: "text-[#94A3B8]" }
        : { text: "Replaces", cls: "text-[#B45309]" }
      : null;

    if (showTwoColumnExcel && excelSnapshot) {
      const pdfMatchedLabel =
        isPdfCompatible && (pdfTrim || (field.sourceLabel && field.source === "missing"))
          ? (field.sourceLabel || "").trim() || (pdfTrim ? field.label : "")
          : "";
      const isPdfChecked = isSharedFieldKey ? isSelected && !isPdfExcluded : isSelected;
      const willUpdate = !isExcelLocked && isPdfChecked && Boolean(pdfTrim);
      const cellRefUpper = excelSnapshot.cellRef.toUpperCase();
      return (
        <tr
          className={`group transition-colors ${
            isPicking
              ? "bg-[#EDF7F2]"
              : isExcelLocked
              ? "bg-[#F8FAFC] hover:bg-[#F1F5F9]"
              : hasError
              ? "bg-[#FEF2F2]/75"
              : hasWarning
              ? "bg-[#FFFBEB]/50"
              : !isPdfChecked
              ? "bg-[#FAFBFD] hover:bg-[#F3F6FA]"
              : "bg-white hover:bg-[#F8FAFC]"
          }`}
        >
          {/* 1. EXCEL -> Labels (with Excel-side keep/update checkbox + inline AI/Remap) */}
          <td className="px-3 py-2.5 align-middle border-b border-r border-[#DCE4EE] w-[23%]">
            <div className="flex items-start gap-2.5 min-w-0">
              {onToggleExcelLock && (
                <button
                  type="button"
                  onClick={() => onToggleExcelLock(cellRefUpper)}
                  title={
                    isExcelLocked
                      ? `Excel cell ${cellRefUpper} is LOCKED (unchecked) — its existing Excel value will be kept untouched. Click to allow updating from PDF.`
                      : `Excel cell ${cellRefUpper} is UNLOCKED (checked) — may be updated from PDF if PDF side is checked. Click to keep existing Excel value as-is.`
                  }
                  aria-label={`Allow updating Excel cell ${excelSnapshot.header}`}
                  aria-pressed={!isExcelLocked}
                  className={`mt-0.5 w-[18px] h-[18px] rounded-[5px] shrink-0 flex items-center justify-center border-2 transition-colors cursor-pointer ${
                    !isExcelLocked
                      ? "bg-[#0C6B41] border-[#0C6B41] text-white"
                      : "bg-white border-[#94A3B8] text-transparent hover:border-[#0C6B41]"
                  }`}
                >
                  <Check className="w-3 h-3 stroke-[3]" aria-hidden="true" />
                </button>
              )}
              <div className="min-w-0 flex-1">
                <div
                  title={`${excelSnapshot.header}${
                    excelSnapshot.expectedEntityRole
                      ? ` [Role: ${excelSnapshot.expectedEntityRole}]`
                      : ""
                  }${
                    excelSnapshot.tracedFormContexts?.length
                      ? ` — Form line (${excelSnapshot.tracedFormContexts[0].sheetName}): "${excelSnapshot.tracedFormContexts[0].sentence}"`
                      : excelSnapshot.tracedFormLabels?.length
                      ? ` — Form sheets say: ${excelSnapshot.tracedFormLabels.slice(0, 3).join(", ")}`
                      : ""
                  }`}
                  className="text-[13px] font-bold text-[#0F172A] leading-snug break-words"
                >
                  {excelSnapshot.header}
                </div>
                <div className="flex flex-wrap items-center gap-x-1.5 gap-y-0.5 mt-1">
                  <span className="text-[10.5px] font-mono font-semibold text-[#0C6B41] bg-[#EFF7F3] border border-[#CBE7D8] px-1.5 py-0.25 rounded tabular-nums">
                    {excelSnapshot.cellRef}
                  </span>
                  {excelSnapshot.aiFormCorrected && (
                    <span
                      title={
                        excelSnapshot.tracedFormContexts?.length
                          ? `Read from ${excelSnapshot.tracedFormContexts[0].sheetName}: "${excelSnapshot.tracedFormContexts[0].sentence}"${
                              excelSnapshot.expectedEntityRole ? ` (Role: ${excelSnapshot.expectedEntityRole})` : ""
                            }`
                          : excelSnapshot.tracedFormLabels?.length
                          ? `Matched using Form sheet labels: ${excelSnapshot.tracedFormLabels.join(", ")}`
                          : "Corrected by offline Form-sheet analyzer"
                      }
                      className="text-[9.5px] font-semibold text-[#0369A1] bg-[#E0F2FE] px-1 rounded"
                    >
                      Form-AI
                    </span>
                  )}
                  {excelSnapshot.expectedEntityRole &&
                    excelSnapshot.expectedEntityRole !== "customer" && (
                      <span
                        title={
                          excelSnapshot.tracedFormContexts?.[0]?.sentence
                            ? `Form sheet expects ${excelSnapshot.expectedEntityRole} here: "${excelSnapshot.tracedFormContexts[0].sentence}"`
                            : `Form sheet expects ${excelSnapshot.expectedEntityRole} value here`
                        }
                        className="text-[9.5px] font-semibold text-[#7C2D12] bg-[#FFEDD5] px-1 rounded capitalize"
                      >
                        {excelSnapshot.expectedEntityRole.replace("-", " ")}
                      </span>
                    )}
                  {onRemapExcelColumn && remapOptions && remapOptions.length > 0 && (
                    <select
                      value={excelSnapshot.fieldKey}
                      onChange={(e) => onRemapExcelColumn(cellRefUpper, e.target.value)}
                      title={`Remap rough Excel label "${excelSnapshot.header}" (${cellRefUpper}) to the exact PDF field. SheetBridge remembers this permanently.`}
                      className="max-w-[125px] text-[9.5px] text-[#475569] bg-transparent border border-transparent hover:border-[#CBD5E1] focus:border-[#0C6B41] rounded px-0.5 py-0 outline-none cursor-pointer"
                    >
                      <option value="">(unmapped)</option>
                      {!remapOptions.some((o) => o.key === excelSnapshot.fieldKey) &&
                        excelSnapshot.fieldKey && (
                          <option value={excelSnapshot.fieldKey}>
                            {excelSnapshot.fieldKey.replace(/_/g, " ")}
                          </option>
                        )}
                      {remapOptions.map((opt) => (
                        <option key={opt.key} value={opt.key}>
                          → {opt.label}
                        </option>
                      ))}
                    </select>
                  )}
                </div>
              </div>
            </div>
          </td>

          {/* 2. EXCEL -> Values */}
          <td className="px-3 py-2.5 align-middle border-b border-r-2 border-r-[#94A3B8] border-b-[#DCE4EE] w-[20%]">
            <div
              dir="auto"
              title={`Current value in Excel sheet (${excelSnapshot.cellRef}): ${excelTrim || "(blank)"}${
                isExcelLocked ? " — locked (kept as-is)" : ""
              }`}
              className={`text-[12.5px] font-mono leading-snug break-words ${
                isExcelLocked
                  ? "text-[#0C6B41] font-semibold"
                  : !isPdfChecked
                  ? "text-[#334155]"
                  : willUpdate && excelTrim && !sameNorm
                  ? "text-[#64748B] line-through decoration-[#DC2626] decoration-[1.5px]"
                  : excelTrim
                  ? "text-[#1E293B] font-medium"
                  : "text-[#94A3B8] font-sans"
              }`}
            >
              {excelTrim || "(blank)"}
            </div>
            {isExcelLocked ? (
              <span className="text-[10.5px] font-semibold text-[#0C6B41] block mt-0.5">
                Locked · kept
              </span>
            ) : !isPdfChecked ? (
              <span className="text-[10.5px] font-semibold text-[#0C6B41] block mt-0.5">
                Kept as-is
              </span>
            ) : willUpdate && excelTrim && !sameNorm ? (
              <span className="text-[10px] font-semibold text-[#B45309] block mt-0.5">
                Will replace
              </span>
            ) : null}
          </td>

          {/* 3. PDF -> Labels */}
          <td className="px-3 py-2.5 align-middle border-b border-r border-[#DCE4EE] w-[19%]">
            <div className="min-w-0">
              <div
                title={
                  pdfMatchedLabel
                    ? `Matched PDF label: ${pdfMatchedLabel}`
                    : "No matching label found in PDF"
                }
                className={`text-[12.5px] leading-snug break-words ${
                  pdfMatchedLabel
                    ? "font-semibold text-[#0F172A]"
                    : "text-[#94A3B8] italic"
                }`}
              >
                {pdfMatchedLabel || "Not in PDF"}
              </div>
              <div
                title={cmp?.reason || field.aiReason || undefined}
                className="text-[10.5px] tabular-nums mt-0.5 flex flex-wrap items-center gap-x-1 text-[#64748B]"
              >
                {isExcelLocked ? (
                  <span className="font-semibold text-[#64748B]">Excel locked</span>
                ) : diffMeta ? (
                  <span className={`font-semibold ${diffMeta.cls}`}>
                    {diffMeta.text}
                  </span>
                ) : null}
                {field.page && <span>· p.{field.page}</span>}
                {field.value && typeof field.confidence === "number" && field.confidence > 0 && (
                  <span>· {field.confidence}%</span>
                )}
              </div>

              {/* Interactive Pick / Teach PDF Popover directly on this Excel row */}
              <div className="relative mt-1">
                <button
                  type="button"
                  onClick={() => setShowPicker((v) => !v)}
                  title={`Select or teach detected PDF label and value for "${excelSnapshot.header}"`}
                  className={`inline-flex items-center gap-1 px-1.5 py-0.5 text-[10.5px] font-medium rounded transition-colors cursor-pointer border ${
                    showPicker
                      ? "bg-[#0C6B41] text-white border-[#0C6B41]"
                      : "text-[#0C6B41] bg-[#EFF7F3] hover:bg-[#D7EEE2] border-[#CBE7D8]"
                  }`}
                >
                  <Search className="w-2.5 h-2.5" />
                  <span>Pick / Teach PDF ▾</span>
                </button>

                {showPicker && (
                  <div
                    className="absolute left-0 top-full mt-1.5 w-[320px] max-w-[90vw] z-40 bg-white border border-[#CBD5E1] rounded-lg shadow-xl p-2.5 text-left text-xs"
                    onClick={(e) => e.stopPropagation()}
                  >
                    <div className="flex items-center justify-between pb-1.5 mb-1.5 border-b border-[#E2E8F0]">
                      <span className="font-semibold text-[#0F172A] truncate">
                        Map to: {excelSnapshot.header} ({excelSnapshot.cellRef})
                      </span>
                      <button
                        type="button"
                        onClick={() => setShowPicker(false)}
                        className="text-[#64748B] hover:text-[#0F172A] p-0.5 cursor-pointer"
                        title="Close popover"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    </div>

                    <input
                      type="text"
                      value={pickerFilter}
                      onChange={(e) => setPickerFilter(e.target.value)}
                      placeholder="Search PDF labels or values..."
                      className="w-full px-2 py-1 text-xs border border-[#CBD5E1] rounded focus:outline-none focus:ring-1 focus:ring-[#0C6B41] focus:border-[#0C6B41] mb-2"
                      autoFocus
                    />

                    <div className="max-h-[160px] overflow-y-auto divide-y divide-[#F1F5F9] border border-[#E2E8F0] rounded mb-2">
                      {matchingPairs.length === 0 ? (
                        <div className="text-[11px] text-[#94A3B8] p-2 text-center">
                          No matching PDF pairs found
                        </div>
                      ) : (
                        matchingPairs.slice(0, 35).map((p) => (
                          <button
                            key={`pair-${p.id || p.label}-${p.page}`}
                            type="button"
                            onClick={() => {
                              if (onTeachExcelRowMapping) {
                                onTeachExcelRowMapping(field.key, p.label, p.value, {
                                  section: p.section,
                                  occurrence: p.occurrence,
                                  page: p.page,
                                  normX: p.normX,
                                  normY: p.normY,
                                  normW: p.normW,
                                  normH: p.normH,
                                });
                              } else {
                                onChangeValue(field.key, p.value);
                              }
                              setShowPicker(false);
                            }}
                            className="w-full text-left p-1.5 hover:bg-[#F0FDF4] transition-colors cursor-pointer group"
                            title={`Map "${p.label}" to ${excelSnapshot.header}`}
                          >
                            <div className="flex items-center justify-between text-[11px]">
                              <span className="font-semibold text-[#0F172A] group-hover:text-[#0C6B41] truncate">
                                {p.label}
                              </span>
                              <span className="text-[9.5px] text-[#64748B] shrink-0 ml-1">
                                p.{p.page}
                              </span>
                            </div>
                            <div
                              dir="auto"
                              className="font-mono text-[10.5px] text-[#334155] truncate mt-0.5"
                            >
                              {p.value || "(blank)"}
                            </div>
                          </button>
                        ))
                      )}
                    </div>

                    <div className="flex flex-col gap-1 pt-1 border-t border-[#E2E8F0] text-[10.5px]">
                      {onStartTargetedGuidedTeach && (
                        <button
                          type="button"
                          onClick={() => {
                            setShowPicker(false);
                            onStartTargetedGuidedTeach(
                              field.key,
                              excelSnapshot.header,
                              excelSnapshot.cellRef
                            );
                          }}
                          className="flex items-center gap-1.5 text-[#0C6B41] hover:bg-[#EFF7F3] p-1 rounded font-medium cursor-pointer"
                        >
                          <Crosshair className="w-3 h-3 shrink-0" />
                          <span>Teach on PDF (Click Label & Value)</span>
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => {
                          setShowPicker(false);
                          onDrawBox(field);
                        }}
                        className="flex items-center gap-1.5 text-[#334155] hover:bg-[#F1F5F9] p-1 rounded cursor-pointer"
                      >
                        <Crop className="w-3 h-3 shrink-0" />
                        <span>Draw Selection Box on PDF</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setShowPicker(false);
                          onChangeValue(field.key, "");
                        }}
                        className="flex items-center gap-1.5 text-[#64748B] hover:bg-[#F1F5F9] p-1 rounded cursor-pointer"
                      >
                        <X className="w-3 h-3 shrink-0" />
                        <span>Keep Blank in PDF</span>
                      </button>
                    </div>
                  </div>
                )}
              </div>
            </div>
          </td>

          {/* 4. PDF -> Values */}
          <td className="px-3 py-2.5 align-middle border-b border-[#DCE4EE] w-[38%]">
            <div className="flex items-center gap-2 min-w-0">
              <button
                type="button"
                onClick={() => {
                  // Keep PDF checkbox strictly independent from Excel lock checkbox.
                  // If multiple Excel cells share this field key, toggle ONLY this cell's PDF exclusion!
                  if (isSharedFieldKey && onTogglePdfExclude) {
                    onTogglePdfExclude(cellRefUpper);
                  } else {
                    onToggleSelect(field.key);
                  }
                }}
                title={
                  isPdfChecked
                    ? isExcelLocked
                      ? `PDF value selected, but Excel cell ${excelSnapshot.cellRef} is locked — unlock the Excel checkbox to apply.`
                      : `Checked — PDF value will replace Excel cell ${excelSnapshot.cellRef} when you click Fill Sheet.`
                    : `Unchecked — click to apply this PDF value to ${excelSnapshot.cellRef}. Leaving unchecked keeps Excel's current value.`
                }
                aria-label={`Include ${excelSnapshot.header}`}
                aria-pressed={isPdfChecked}
                className={`w-[18px] h-[18px] rounded-[5px] shrink-0 flex items-center justify-center border-2 transition-colors cursor-pointer ${
                  isPdfChecked
                    ? isExcelLocked
                      ? "bg-[#94A3B8] border-[#94A3B8] text-white"
                      : "bg-[#0C6B41] border-[#0C6B41] text-white"
                    : "bg-white border-[#94A3B8] text-transparent hover:border-[#0C6B41]"
                }`}
              >
                <Check className="w-3 h-3 stroke-[3]" aria-hidden="true" />
              </button>

              <input
                type="text"
                dir="auto"
                value={field.value}
                onFocus={() => onFocusField(field)}
                onChange={(e) => onChangeValue(field.key, e.target.value)}
                placeholder="(blank in PDF)"
                className={`flex-1 min-w-[115px] px-2.5 py-1.5 text-[13px] font-mono font-medium border rounded-md transition-colors focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/25 focus:border-[#0C6B41] ${
                  hasError
                    ? "border-[#FCA5A5] bg-[#FEF2F2] text-[#7F1D1D]"
                    : !isExcelLocked && isPdfChecked && pdfTrim
                    ? "border-[#86C8A8] bg-[#EFFAF4] text-[#0F172A]"
                    : "border-[#CBD5E1] bg-white text-[#0F172A] hover:border-[#94A3B8]"
                } ${
                  field.type === "currency" || field.type === "number"
                    ? "tabular-nums text-right"
                    : "text-start"
                }`}
              />

              {splitActionLabel && onSplitAction && field.value.trim() !== "" && (
                <button
                  type="button"
                  onClick={onSplitAction}
                  title={
                    splitActionLabel === "Split L1/L2"
                      ? "Break single-line Current Address into Address Line 1 (street/chak) and Line 2 (Tehsil/District) automatically."
                      : "Split combined Branch string (e.g. 1894 CHOWK AZAM) into separate Branch Code and Branch Name fields."
                  }
                  className="inline-flex items-center gap-1 px-1.5 py-1 text-[10.5px] font-semibold text-[#0C6B41] bg-[#EDF7F2] border border-[#B6DEC9] rounded hover:bg-[#D7EEE2] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <Scissors className="w-3 h-3" aria-hidden="true" />
                  {splitActionLabel}
                </button>
              )}

              {showRemember && (
                <button
                  type="button"
                  onClick={() => onRemember(field)}
                  title="Save this label mapping so future PDFs extract accurately"
                  className="inline-flex items-center gap-1 px-1.5 py-1 text-[10.5px] font-semibold text-[#0C6B41] bg-[#EDF7F2] rounded hover:bg-[#D7EEE2] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <BookmarkCheck className="w-3 h-3" aria-hidden="true" />
                  Save
                </button>
              )}

              {isTaught && (
                <span className="text-[10.5px] font-medium text-[#0C6B41] whitespace-nowrap shrink-0">
                  Saved
                </span>
              )}

              <div
                className={`flex items-center gap-0.5 shrink-0 transition-opacity duration-150 ${
                  anyToolActive
                    ? "opacity-100"
                    : "opacity-100 sm:opacity-45 sm:group-hover:opacity-100 sm:group-focus-within:opacity-100"
                }`}
              >
                {field.value.trim() !== "" && (
                  <button
                    type="button"
                    title={isCopied ? "Copied!" : `Copy ${excelSnapshot.header} value to clipboard`}
                    onClick={() => onCopy(field.key, field.value)}
                    className="p-1 rounded text-[#64748B] hover:bg-[#F1F5F9] hover:text-[#0C6B41] transition-colors shrink-0 cursor-pointer"
                    aria-label={`Copy ${excelSnapshot.header}`}
                  >
                    {isCopied ? (
                      <Check className="w-3.5 h-3.5 text-[#0C6B41]" />
                    ) : (
                      <Copy className="w-3.5 h-3.5" />
                    )}
                  </button>
                )}

                {canHighlight && (
                  <button
                    type="button"
                    title={
                      isHighlighted
                        ? `Hide highlight box for "${excelSnapshot.header}" on PDF`
                        : `Highlight where "${excelSnapshot.header}" was read on PDF page ${field.page}`
                    }
                    onClick={() => onHighlight(field)}
                    aria-pressed={isHighlighted}
                    className={`p-1 rounded transition-colors shrink-0 cursor-pointer ${
                      isHighlighted
                        ? "bg-[#0C6B41] text-white hover:bg-[#095534]"
                        : "text-[#64748B] hover:bg-[#F1F5F9] hover:text-[#0C6B41]"
                    }`}
                    aria-label={isHighlighted ? `Hide ${excelSnapshot.header} on PDF` : `Show ${excelSnapshot.header} on PDF`}
                  >
                    {isHighlighted ? <EyeOff className="w-3.5 h-3.5" /> : <Eye className="w-3.5 h-3.5" />}
                  </button>
                )}

                <button
                  type="button"
                  title="Draw a selection box directly on the PDF page to read this field"
                  onClick={() => onDrawBox(field)}
                  className={`p-1 rounded transition-colors shrink-0 cursor-pointer ${
                    isBoxPickingThis
                      ? "bg-[#0C6B41] text-white"
                      : "text-[#64748B] hover:bg-[#EDF7F2] hover:text-[#0C6B41]"
                  }`}
                  aria-label={`Draw box for ${excelSnapshot.header}`}
                >
                  <Crop className="w-3.5 h-3.5" />
                </button>

                <button
                  type="button"
                  title="Pick the right value from Form Pairs or Lines to teach this field"
                  onClick={() => onPickToggle(field.key)}
                  className={`p-1 rounded transition-colors shrink-0 cursor-pointer ${
                    isPicking
                      ? "bg-[#0C6B41] text-white"
                      : "text-[#64748B] hover:bg-[#EDF7F2] hover:text-[#0C6B41]"
                  }`}
                  aria-label={`Teach ${excelSnapshot.header}`}
                >
                  <Crosshair className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>

            {field.aiSuggestion && (
              <div className="mt-1.5 flex flex-wrap items-center justify-between gap-2 px-2 py-1 bg-[#F7FEF9] border border-[#CBEAD9] rounded text-[10.5px]">
                <span className="text-[#14532D] min-w-0 truncate">
                  <span className="font-semibold">Suggest:</span>{" "}
                  <span dir="auto" className="font-mono text-[#0F172A]">
                    {field.aiSuggestion.suggestedValue}
                  </span>
                  <span className="text-[#64748B] ml-1">· {field.aiSuggestion.reason}</span>
                </span>
                <div className="flex items-center gap-1 shrink-0">
                  <button
                    type="button"
                    onClick={() => onApplySuggestion(field.key)}
                    title="Accept this suggested value and copy it into the field box."
                    className="inline-flex items-center gap-0.5 px-1.5 py-0.5 text-[10.5px] font-medium text-white bg-[#0C6B41] rounded hover:bg-[#095534] whitespace-nowrap cursor-pointer"
                  >
                    <Check className="w-3 h-3" aria-hidden="true" />
                    Apply
                  </button>
                  <button
                    type="button"
                    onClick={() => onDismissSuggestion(field.key)}
                    title="Ignore this suggestion and keep the current field value unchanged."
                    aria-label={`Dismiss suggestion for ${excelSnapshot.header}`}
                    className="p-0.5 text-[#64748B] hover:text-[#0F172A] cursor-pointer"
                  >
                    <X className="w-3 h-3" aria-hidden="true" />
                  </button>
                </div>
              </div>
            )}

            {fieldIssues.length > 0 && (
              <div className="mt-1 space-y-0.5">
                {fieldIssues.map((iss, idx) => (
                  <p
                    key={`${field.key}-iss-${idx}`}
                    className={`text-[10.5px] flex items-center gap-1 ${
                      iss.severity === "error" ? "text-[#991B1B]" : "text-[#B45309]"
                    }`}
                  >
                    <AlertTriangle className="w-3 h-3 shrink-0" aria-hidden="true" />
                    {iss.message}
                  </p>
                ))}
              </div>
            )}
          </td>
        </tr>
      );
    }

    return (
      <div
        className={`group px-4 py-2.5 flex flex-col gap-1.5 transition-colors ${
          isPicking
            ? "bg-[#EDF7F2]"
            : hasError
            ? "bg-[#FEF2F2]/70"
            : hasWarning
            ? "bg-[#FFFBEB]/45"
            : !isSelected
            ? "bg-[#FAFBFD] opacity-75 hover:opacity-95"
            : "hover:bg-[#F8FAFC]"
        }`}
      >
        <div className="flex flex-col sm:flex-row sm:items-center gap-2.5">
          <div className="sm:w-52 shrink-0 flex items-center gap-2.5 min-w-0">
            <button
              type="button"
              onClick={() => onToggleSelect(field.key)}
              title={
                isSelected
                  ? `Checked — will replace "${excelSnapshot?.cellRef || field.label}" inside your Data sheet when you click Fill Sheet.`
                  : `Unchecked — click to include "${field.label}". Keeping it unchecked leaves the existing Excel sheet value untouched.`
              }
              aria-label={`Include ${field.label}`}
              aria-pressed={isSelected}
              className={`w-[18px] h-[18px] rounded-full shrink-0 flex items-center justify-center border transition-colors ${
                isSelected
                  ? "bg-[#0C6B41] border-[#0C6B41] text-white"
                  : "bg-white border-[#CBD5E1] text-transparent hover:border-[#0C6B41]"
              }`}
            >
              <Check className="w-2.5 h-2.5 stroke-[3]" aria-hidden="true" />
            </button>
            <div className="min-w-0 flex-1">
              <div className="flex items-center gap-1.5 min-w-0">
                <span className="text-[12.5px] font-medium text-[#0F172A] block truncate leading-tight">
                  {excelSnapshot?.header || field.label}
                </span>
                {excelSnapshot?.cellRef && (
                  <span className="text-[10px] font-mono text-[#0C6B41] bg-[#EDF7F2] px-1 rounded shrink-0 tabular-nums">
                    {excelSnapshot.cellRef}
                  </span>
                )}
              </div>
              <span
                title={field.aiReason || undefined}
                className={`text-[11px] block truncate tabular-nums mt-0.5 ${
                  hasError
                    ? "text-[#B91C1C] font-medium"
                    : hasWarning
                    ? "text-[#B45309] font-medium"
                    : field.source === "learned" || field.source === "mini-ai"
                    ? "text-[#0C6B41]"
                    : field.value
                    ? "text-[#64748B]"
                    : "text-[#94A3B8]"
                }`}
              >
                {field.aiReason
                  ? field.aiReason
                  : `${SOURCE_LABELS[field.source]}${field.page ? ` · p.${field.page}` : ""}${
                      field.value && typeof field.confidence === "number" && field.confidence > 0
                        ? ` · ${field.confidence}%`
                        : ""
                    }`}
              </span>
              {excelSnapshot && (
                <span
                  title={`Current value in Excel Data sheet (${excelSnapshot.cellRef}): ${excelSnapshot.value || "(empty)"}. ${
                    isSelected
                      ? "Will be replaced when you click Fill Sheet."
                      : "Unchecked: existing value in Excel will be preserved."
                  }`}
                  className="text-[10.5px] block truncate text-[#475569] mt-0.5 tabular-nums"
                >
                  <span className="text-[#94A3B8]">In Excel:</span>{" "}
                  <span className="font-mono">
                    {excelSnapshot.value ? excelSnapshot.value : "(blank)"}
                  </span>
                  {!isSelected && (
                    <span className="text-[#0C6B41] font-medium ml-1">· Kept</span>
                  )}
                </span>
              )}
            </div>
          </div>

          <div className="flex-1 flex items-center gap-1.5 min-w-0">
            <input
              type="text"
              dir="auto"
              value={field.value}
              onFocus={() => onFocusField(field)}
              onChange={(e) => onChangeValue(field.key, e.target.value)}
              placeholder="—"
              className={`flex-1 min-w-0 px-3 py-1.5 text-[12.5px] font-mono border rounded-lg transition-colors focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/20 focus:border-[#0C6B41] ${
                hasError
                  ? "border-[#FCA5A5] bg-white text-[#7F1D1D]"
                  : field.source === "learned" || field.source === "mini-ai"
                  ? "border-[#BDE2CF] bg-[#F6FBF8] text-[#0F172A]"
                  : "border-[#E2E8F0] bg-white text-[#0F172A] hover:border-[#CBD5E1]"
              } ${
                field.type === "currency" || field.type === "number"
                  ? "tabular-nums text-right"
                  : "text-start"
              }`}
            />

            {showRemember && (
              <button
                type="button"
                onClick={() => onRemember(field)}
                title="Save this label mapping so future PDFs extract accurately"
                className="inline-flex items-center gap-1 px-2.5 py-1.5 text-[11px] font-semibold text-[#0C6B41] bg-[#EDF7F2] rounded-lg hover:bg-[#D7EEE2] transition-colors whitespace-nowrap shrink-0"
              >
                <BookmarkCheck className="w-3.5 h-3.5" aria-hidden="true" />
                Remember
              </button>
            )}

            {splitActionLabel && onSplitAction && field.value.trim() !== "" && (
              <button
                type="button"
                onClick={onSplitAction}
                title={
                  splitActionLabel === "Split L1/L2"
                    ? "Break single-line Current Address into Address Line 1 (street/chak) and Line 2 (Tehsil/District) automatically."
                    : "Split combined Branch string (e.g. 1894 CHOWK AZAM) into separate Branch Code and Branch Name fields."
                }
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-[#0C6B41] bg-[#EDF7F2] border border-[#B6DEC9] rounded-lg hover:bg-[#D7EEE2] transition-colors whitespace-nowrap shrink-0"
              >
                <Scissors className="w-3 h-3" aria-hidden="true" />
                {splitActionLabel}
              </button>
            )}

            {isTaught && (
              <span className="text-[11px] font-medium text-[#0C6B41] whitespace-nowrap shrink-0 px-1.5">
                Saved
              </span>
            )}

            <div
              className={`flex items-center gap-1 shrink-0 transition-opacity duration-150 ${
                anyToolActive
                  ? "opacity-100"
                  : "opacity-100 sm:opacity-35 sm:group-hover:opacity-100 sm:group-focus-within:opacity-100"
              }`}
            >
              {field.value.trim() !== "" && (
                <button
                  type="button"
                  title={isCopied ? "Copied!" : `Copy ${field.label} value to clipboard`}
                  onClick={() => onCopy(field.key, field.value)}
                  className="p-1.5 rounded-lg text-[#64748B] hover:bg-[#F1F5F9] hover:text-[#0C6B41] transition-colors shrink-0"
                  aria-label={`Copy ${field.label}`}
                >
                  {isCopied ? (
                    <Check className="w-3.5 h-3.5 text-[#0C6B41]" />
                  ) : (
                    <Copy className="w-3.5 h-3.5" />
                  )}
                </button>
              )}

              {canHighlight && (
                <button
                  type="button"
                  title={
                    isHighlighted
                      ? `Hide highlight box for "${field.label}" on PDF`
                      : `Highlight where "${field.label}" was read on PDF page ${field.page}`
                  }
                  onClick={() => onHighlight(field)}
                  aria-pressed={isHighlighted}
                  className={`p-1.5 rounded-lg transition-colors shrink-0 ${
                    isHighlighted
                      ? "bg-[#0C6B41] text-white hover:bg-[#095534]"
                      : "text-[#64748B] hover:bg-[#F1F5F9] hover:text-[#0C6B41]"
                  }`}
                  aria-label={isHighlighted ? `Hide ${field.label} on PDF` : `Show ${field.label} on PDF`}
                >
                  {isHighlighted ? <EyeOff className="w-3.5 h-3.5" /> : <Eye className="w-3.5 h-3.5" />}
                </button>
              )}

              <button
                type="button"
                title="Draw a selection box directly on the PDF page to read this field"
                onClick={() => onDrawBox(field)}
                className={`p-1.5 rounded-lg transition-colors shrink-0 ${
                  isBoxPickingThis
                    ? "bg-[#0C6B41] text-white"
                    : "text-[#64748B] hover:bg-[#EDF7F2] hover:text-[#0C6B41]"
                }`}
                aria-label={`Draw box for ${field.label}`}
              >
                <Crop className="w-3.5 h-3.5" />
              </button>

              <button
                type="button"
                title="Pick the right value from Form Pairs or Lines to teach this field"
                onClick={() => onPickToggle(field.key)}
                className={`p-1.5 rounded-lg transition-colors shrink-0 ${
                  isPicking
                    ? "bg-[#0C6B41] text-white"
                    : "text-[#64748B] hover:bg-[#EDF7F2] hover:text-[#0C6B41]"
                }`}
                aria-label={`Teach ${field.label}`}
              >
                <Crosshair className="w-3.5 h-3.5" />
              </button>
            </div>
          </div>
        </div>

        {field.aiSuggestion && (
          <div className="sm:pl-[200px] flex flex-wrap items-center justify-between gap-2 px-2.5 py-1.5 bg-[#F7FEF9] border border-[#CBEAD9] rounded text-[11px]">
            <span className="text-[#14532D] min-w-0 truncate">
              <span className="font-semibold">Suggest:</span>{" "}
              <span dir="auto" className="font-mono text-[#0F172A]">
                {field.aiSuggestion.suggestedValue}
              </span>
              <span className="text-[#64748B] ml-1.5">
                · {field.aiSuggestion.reason}
              </span>
            </span>
            <div className="flex items-center gap-1.5 shrink-0">
              <button
                type="button"
                onClick={() => onApplySuggestion(field.key)}
                title="Accept this suggested value and copy it into the field box."
                className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-white bg-[#0C6B41] rounded hover:bg-[#095534] whitespace-nowrap"
              >
                <Check className="w-3 h-3" aria-hidden="true" />
                Apply
              </button>
              <button
                type="button"
                onClick={() => onDismissSuggestion(field.key)}
                title="Ignore this suggestion and keep the current field value unchanged."
                aria-label={`Dismiss suggestion for ${field.label}`}
                className="p-0.5 text-[#64748B] hover:text-[#0F172A]"
              >
                <X className="w-3 h-3" aria-hidden="true" />
              </button>
            </div>
          </div>
        )}

        {fieldIssues.length > 0 && (
          <div className="sm:pl-[200px] space-y-0.5">
            {fieldIssues.map((iss, idx) => (
              <p
                key={`${field.key}-iss-${idx}`}
                className={`text-[11px] flex items-center gap-1 ${
                  iss.severity === "error" ? "text-[#991B1B]" : "text-[#B45309]"
                }`}
              >
                <AlertTriangle className="w-3 h-3 shrink-0" aria-hidden="true" />
                {iss.message}
              </p>
            ))}
          </div>
        )}
      </div>
    );
  }
);

export const ExtractView: React.FC<ExtractViewProps> = ({
  templates,
  activeTemplate,
  onSelectTemplate,
  autoDetectTemplate,
  onToggleAutoDetect,
  autoAppendRows,
  onToggleAutoAppend,
  currentPdf,
  currentExtraction,
  isProcessing,
  batchNotice,
  lastError,
  onDismissError,
  onDismissNotice,
  rowCount,
  allRows,
  learnedCount,
  onFilesSelected,
  onUpdateFieldValue,
  onTeachField,
  onTeachExcelRowMapping,
  onCommitCurrentRow,
  onUpdateExistingRow,
  onOpenSheet,
  selectedFieldKeys,
  onChangeSelectedFieldKeys,
  lockedExcelCellRefs,
  onChangeLockedExcelCellRefs,
  excludedPdfCellRefs,
  onChangeExcludedPdfCellRefs,
  onAiFixLabelsFromForms,
  onRemapExcelColumn,
  activeWorkbookName,
  workbookProfiles = [],
  activeWorkbook = null,
  onSelectWorkbook,
  onUploadWorkbook,
  excelCurrentValues = {},
  excelOrderedFields = [],
  onFillActiveWorkbook,
  onOpenWorkbook,
  onSplitAddressFields,
  onSplitBranchFields,
  isFillingWorkbook,
  applicantRole,
  onChangeApplicantRole,
  isCurrentApproved,
  onApproveCurrent,
  isAiReading,
  isAiAuditing,
  aiAuditResult,
  onAiReadForm,
  onDeepRescueFields,
  onAiAuditRecord,
  onApplyAiSuggestion,
  onApplyAllAiSuggestions,
  onApplyFieldSuggestion,
  onDismissFieldSuggestion,
  onNormalizeFields,
  onDismissAiAudit,
  aiConfig,
  onChangeAiConfig,
  customSynonyms,
  onAddCustomSynonym,
  onDeleteCustomSynonym,
  onUndoLastLearn,
  canUndoLearn,
  onUndoLastFieldEdit,
  canUndoFieldEdit,
  excelSyncedColCount,
  excelMappedKeys,
  autoSelectExcelOnly = true,
  onToggleAutoSelectExcelOnly,
  boxLayoutProfiles = [],
  onSaveBoxLayoutRect,
  onDeleteBoxLayoutProfile,
  batchPosition,
  onStepBatch,
  jointPacketMode,
  onChangeJointPacketMode,
  packetType,
  onChangePacketType,
  accountCategory,
  onChangeAccountCategory,
  packetFlags,
  onChangePacketFlags,
}) => {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const workbookFileInputRef = useRef<HTMLInputElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const previewScrollRef = useRef<HTMLDivElement>(null);
  const highlightBoxRef = useRef<HTMLDivElement>(null);
  const renderSeqRef = useRef(0);
  const textFilterRef = useRef<HTMLInputElement>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [leftTab, setLeftTab] = useState<"pairs" | "preview" | "text">("pairs");
  const [pageNumber, setPageNumber] = useState(1);
  const [pdfZoom, setPdfZoom] = useState<"fit" | 100 | 125 | 150>(() => {
    try {
      const saved = localStorage.getItem("sb_pref_pdf_zoom_v1");
      if (saved === "100") return 100;
      if (saved === "125") return 125;
      if (saved === "150") return 150;
    } catch {
      // Ignore storage errors
    }
    return "fit";
  });
  useEffect(() => {
    try {
      localStorage.setItem("sb_pref_pdf_zoom_v1", String(pdfZoom));
    } catch {
      // Ignore storage errors
    }
  }, [pdfZoom]);
  const [textFilter, setTextFilter] = useState("");
  const [columnFilter, setColumnFilter] = useState<"all" | "left" | "right">("all");
  const [fieldFilter, setFieldFilter] = useState<"excel" | "all" | "core" | "filled" | "blank" | "issues">(
    () => (activeWorkbook ? "excel" : "all")
  );
  const [copiedFieldKey, setCopiedFieldKey] = useState<string | null>(null);
  const [copiedSummary, setCopiedSummary] = useState(false);
  const [highlightField, setHighlightField] = useState<ExtractedFieldValue | null>(null);
  const [pickingFieldKey, setPickingFieldKey] = useState<string | null>(null);
  const [guidedTeachStep, setGuidedTeachStep] = useState<"idle" | "pick-label" | "pick-value" | "confirm">("idle");
  const [draftTeach, setDraftTeach] = useState<{
    sourceLabel: string;
    value: string;
    section?: string;
    occurrence?: number;
    page?: number;
    normX?: number;
    normY?: number;
    normW?: number;
    normH?: number;
    targetFieldKey: string;
    targetExcelHeader?: string;
    targetCellRef?: string;
  } | null>(null);
  const [renderError, setRenderError] = useState<string | null>(null);
  const [isRenderingPage, setIsRenderingPage] = useState(false);
  const [justAdded, setJustAdded] = useState(false);
  const [taughtKeys, setTaughtKeys] = useState<Set<string>>(new Set());
  const [showCompare, setShowCompare] = useState(false);
  const [showExtraPdfFields, setShowExtraPdfFields] = useState(false);
  const [showAiDrawer, setShowAiDrawer] = useState(false);
  const pageWrapRef = useRef<HTMLDivElement>(null);
  const splitContainerRef = useRef<HTMLDivElement>(null);
  const {
    layout: splitLayout,
    isDesktop: isSplitDesktop,
    setLeftPct: setSplitLeftPct,
    setPanelHeight: setSplitPanelHeight,
    toggleLock: toggleSplitLock,
    resetLayout: resetSplitLayout,
  } = usePanelLayout("sb_layout_extract_v1", {
    leftPct: 34,
    panelHeight: 680,
    locked: false,
  });
  const [leftCollapsed, setLeftCollapsed] = useState(false);
  useEffect(() => {
    if (!currentPdf) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && e.key.toLowerCase() === "f") {
        e.preventDefault();
        setLeftCollapsed(false);
        setLeftTab((prev) => (prev === "preview" ? "pairs" : prev));
        window.setTimeout(() => {
          textFilterRef.current?.focus();
          textFilterRef.current?.select();
        }, 40);
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [currentPdf]);
  const [boxSelectMode, setBoxSelectMode] = useState(false);
  const [dragBoxStart, setDragBoxStart] = useState<{ x: number; y: number } | null>(null);
  const [dragBoxCurr, setDragBoxCurr] = useState<{ x: number; y: number } | null>(null);
  const [capturedBox, setCapturedBox] = useState<{
    text: string;
    page: number;
    normX: number;
    normY: number;
    normW: number;
    normH: number;
    targetKey: string;
    ocrUsed?: boolean;
  } | null>(null);
  const [isBoxOcrReading, setIsBoxOcrReading] = useState(false);

  useEffect(() => {
    setPageNumber(1);
    setTextFilter("");
    setColumnFilter("all");
    setFieldFilter(activeWorkbook ? "excel" : "all");
    setPickingFieldKey(null);
    setGuidedTeachStep("idle");
    setDraftTeach(null);
    setJustAdded(false);
    setRenderError(null);
    setTaughtKeys(new Set());
    setShowCompare(false);
    setHighlightField(null);
    setBoxSelectMode(false);
    setDragBoxStart(null);
    setDragBoxCurr(null);
    setCapturedBox(null);
    if (currentPdf) {
      setLeftTab(currentPdf.ocrUsed || currentPdf.pairs.length === 0 ? "preview" : "pairs");
    }
  }, [currentPdf?.fileName, currentPdf?.extractedAt, activeWorkbook?.id]);

  useEffect(() => {
    if (!currentPdf || leftTab !== "preview" || !canvasRef.current) return;
    let cancelled = false;
    const seq = ++renderSeqRef.current;
    setRenderError(null);
    setIsRenderingPage(true);

    const scale = pdfZoom === "fit" ? 1.2 : (pdfZoom / 100) * 1.15;
    renderPdfPageToCanvas(
      currentPdf.buffer,
      pageNumber,
      canvasRef.current,
      scale,
      () => cancelled || seq !== renderSeqRef.current
    )
      .catch((err) => {
        if (!cancelled && seq === renderSeqRef.current) {
          setRenderError(err instanceof Error ? err.message : "Could not render PDF page.");
        }
      })
      .finally(() => {
        if (!cancelled && seq === renderSeqRef.current) setIsRenderingPage(false);
      });

    return () => {
      cancelled = true;
    };
  }, [currentPdf, pageNumber, leftTab, pdfZoom]);

  useEffect(() => {
    if (leftTab !== "preview" || isRenderingPage) return;
    if (!highlightField || highlightField.page !== pageNumber) return;
    const timer = window.setTimeout(() => {
      highlightBoxRef.current?.scrollIntoView({ block: "center", inline: "nearest", behavior: "smooth" });
    }, 60);
    return () => window.clearTimeout(timer);
  }, [highlightField, pageNumber, leftTab, isRenderingPage, pdfZoom]);

  // Auto-detect if this extracted PDF matches an existing row in the Master Sheet
  const matchedExisting = useMemo(() => {
    if (!currentExtraction) return null;
    return findMatchingMasterRow(currentExtraction.rowValues, activeTemplate, allRows);
  }, [currentExtraction, activeTemplate, allRows]);

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      onFilesSelected(e.dataTransfer.files);
    }
  };

  const guessTargetFieldKey = (labelText: string): string => {
    const norm = labelText.toLowerCase();
    const hit = activeTemplate.fields.find(
      (f) =>
        f.label.toLowerCase() === norm ||
        f.key.replace(/_/g, " ") === norm ||
        f.anchors.some((a) => norm.includes(a.toLowerCase()))
    );
    return hit?.key || activeTemplate.fields[0]?.key || "";
  };

  const handlePairClick = (pair: FormKeyValuePair) => {
    if (guidedTeachStep === "pick-label" || guidedTeachStep === "pick-value") {
      if (guidedTeachStep === "pick-value" && draftTeach) {
        setDraftTeach({
          ...draftTeach,
          value: pair.value || pair.label,
        });
        setGuidedTeachStep("confirm");
        return;
      }
      setDraftTeach({
        sourceLabel: pair.label,
        value: pair.value,
        section: pair.section,
        occurrence: pair.occurrence,
        page: pair.page,
        normX: pair.normX,
        normY: pair.normY,
        normW: pair.normW,
        normH: pair.normH,
        targetFieldKey: guessTargetFieldKey(pair.label),
      });
      setGuidedTeachStep("confirm");
      return;
    }
    if (!pickingFieldKey) return;
    onUpdateFieldValue(pickingFieldKey, pair.value, {
      sourceLabel: pair.label,
      section: pair.section,
      occurrence: pair.occurrence,
      page: pair.page,
      normX: pair.normX,
      normY: pair.normY,
      normW: pair.normW,
      normH: pair.normH,
      matchedLine: `${pair.label}: ${pair.value || "(blank)"}`,
    });
    setPickingFieldKey(null);
  };

  const handleLineClick = (lineText: string, page: number) => {
    if (guidedTeachStep === "pick-label") {
      const colonIdx = lineText.indexOf(":");
      if (colonIdx > 0 && colonIdx < lineText.length - 1) {
        const label = lineText.slice(0, colonIdx).trim();
        const value = lineText.slice(colonIdx + 1).trim();
        setDraftTeach({
          sourceLabel: label,
          value,
          page,
          targetFieldKey: guessTargetFieldKey(label),
        });
        setGuidedTeachStep("confirm");
      } else {
        const cleanLabel = lineText.trim();
        setDraftTeach({
          sourceLabel: cleanLabel,
          value: "",
          page,
          targetFieldKey: guessTargetFieldKey(cleanLabel),
        });
        setGuidedTeachStep("pick-value");
      }
      return;
    }
    if (guidedTeachStep === "pick-value" && draftTeach) {
      setDraftTeach({ ...draftTeach, value: lineText.trim() });
      setGuidedTeachStep("confirm");
      return;
    }
    if (!pickingFieldKey) return;
    const colonIdx = lineText.indexOf(":");
    const hasLabel = colonIdx > 0 && colonIdx < lineText.length - 1;
    const value = hasLabel ? lineText.slice(colonIdx + 1).trim() : lineText.trim();
    const label = hasLabel ? lineText.slice(0, colonIdx).trim() : undefined;
    onUpdateFieldValue(pickingFieldKey, value, {
      sourceLabel: label,
      page,
      matchedLine: lineText,
    });
    setPickingFieldKey(null);
  };

  const handleStartGuidedTeach = () => {
    if (guidedTeachStep !== "idle") {
      setGuidedTeachStep("idle");
      setDraftTeach(null);
      return;
    }
    setPickingFieldKey(null);
    setDraftTeach(null);
    setGuidedTeachStep("pick-label");
    setLeftTab(currentPdf && currentPdf.pairs.length > 0 ? "pairs" : "text");
  };

  const handleConfirmDraftTeach = () => {
    if (!draftTeach || !draftTeach.targetFieldKey) return;
    if (onTeachExcelRowMapping) {
      onTeachExcelRowMapping(
        draftTeach.targetFieldKey,
        draftTeach.sourceLabel,
        draftTeach.value,
        {
          section: draftTeach.section,
          occurrence: draftTeach.occurrence,
          page: draftTeach.page,
          normX: draftTeach.normX,
          normY: draftTeach.normY,
          normW: draftTeach.normW,
          normH: draftTeach.normH,
        }
      );
    } else {
      const targetField = currentExtraction?.fields.find((f) => f.key === draftTeach.targetFieldKey);
      onUpdateFieldValue(draftTeach.targetFieldKey, draftTeach.value, {
        sourceLabel: draftTeach.sourceLabel,
        section: draftTeach.section,
        occurrence: draftTeach.occurrence,
        page: draftTeach.page,
        normX: draftTeach.normX,
        normY: draftTeach.normY,
        matchedLine: `${draftTeach.sourceLabel}: ${draftTeach.value || "(blank)"}`,
      });
      if (targetField) {
        onTeachField({
          ...targetField,
          value: draftTeach.value,
          sourceLabel: draftTeach.sourceLabel,
          section: draftTeach.section,
          occurrence: draftTeach.occurrence,
          page: draftTeach.page,
          normX: draftTeach.normX,
          normY: draftTeach.normY,
        });
        setTaughtKeys((prev) => new Set(prev).add(targetField.key));
      }
    }
    setDraftTeach(null);
    setGuidedTeachStep("idle");
  };

  const extractTextInNormalizedRect = (
    page: number,
    minX: number,
    minY: number,
    maxX: number,
    maxY: number
  ): string => {
    if (!currentPdf) return "";
    const dim = currentPdf.pageDimensions?.[page] || { width: 612, height: 792 };
    const safeW = dim.width || 612;
    const safeH = dim.height || 792;

    const hits: { x: number; y: number; text: string }[] = [];
    for (const line of currentPdf.lines) {
      if (line.page !== page) continue;
      if (line.tokens && line.tokens.length > 0) {
        for (const tok of line.tokens) {
          const cx = (tok.x + Math.max(2, tok.width) * 0.5) / safeW;
          const cy = 1 - (tok.y + Math.max(2, tok.height || 8) * 0.5) / safeH;
          if (cx >= minX && cx <= maxX && cy >= minY && cy <= maxY) {
            hits.push({ x: cx, y: cy, text: tok.text.trim() });
          }
        }
      } else {
        const cx = line.x / safeW;
        const cy = 1 - line.y / safeH;
        if (cx >= minX && cx <= maxX && cy >= minY && cy <= maxY) {
          hits.push({ x: cx, y: cy, text: line.text.trim() });
        }
      }
    }

    if (hits.length === 0) {
      // Fallback: match overlapping detected pairs
      const pairHits = currentPdf.pairs.filter(
        (p) =>
          p.page === page &&
          p.normX >= minX - 0.04 &&
          p.normX <= maxX + 0.04 &&
          p.normY >= minY - 0.04 &&
          p.normY <= maxY + 0.04
      );
      return pairHits
        .map((p) => (p.value || p.label).trim())
        .filter(Boolean)
        .join(" ")
        .trim();
    }

    // Sort top-to-bottom (row tolerance 0.015), then left-to-right
    hits.sort((a, b) => {
      if (Math.abs(a.y - b.y) > 0.015) return a.y - b.y;
      return a.x - b.x;
    });
    return hits
      .map((h) => h.text)
      .filter(Boolean)
      .join(" ")
      .replace(/\s+/g, " ")
      .trim();
  };

  const getPointerNormCoords = (e: React.MouseEvent<HTMLDivElement>) => {
    const el = pageWrapRef.current;
    if (!el) return null;
    const rect = el.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) return null;
    return {
      x: Math.max(0, Math.min(1, (e.clientX - rect.left) / rect.width)),
      y: Math.max(0, Math.min(1, (e.clientY - rect.top) / rect.height)),
    };
  };

  const handleBoxPointerDown = (e: React.MouseEvent<HTMLDivElement>) => {
    if (!boxSelectMode || e.button !== 0 || isRenderingPage) return;
    const pt = getPointerNormCoords(e);
    if (!pt) return;
    e.preventDefault();
    setDragBoxStart(pt);
    setDragBoxCurr(pt);
    setCapturedBox(null);
  };

  const handleBoxPointerMove = (e: React.MouseEvent<HTMLDivElement>) => {
    if (!dragBoxStart) return;
    const pt = getPointerNormCoords(e);
    if (pt) setDragBoxCurr(pt);
  };

  const handleBoxPointerUp = async () => {
    if (!dragBoxStart || !dragBoxCurr) return;
    const minX = Math.min(dragBoxStart.x, dragBoxCurr.x);
    const maxX = Math.max(dragBoxStart.x, dragBoxCurr.x);
    const minY = Math.min(dragBoxStart.y, dragBoxCurr.y);
    const maxY = Math.max(dragBoxStart.y, dragBoxCurr.y);
    setDragBoxStart(null);
    setDragBoxCurr(null);

    if (maxX - minX < 0.015 || maxY - minY < 0.01) return;

    const extracted = extractTextInNormalizedRect(pageNumber, minX, minY, maxX, maxY);
    const defaultTarget =
      pickingFieldKey ||
      draftTeach?.targetFieldKey ||
      currentExtraction?.fields.find((f) => !f.value.trim())?.key ||
      activeTemplate.fields[0]?.key ||
      "";
    const boxNorm = {
      page: pageNumber,
      normX: Math.round(minX * 1000) / 1000,
      normY: Math.round(minY * 1000) / 1000,
      normW: Math.round((maxX - minX) * 1000) / 1000,
      normH: Math.round((maxY - minY) * 1000) / 1000,
      targetKey: defaultTarget,
    };

    setCapturedBox({ text: extracted, ...boxNorm });

    // If PDF text tokens are empty inside the drawn box (scanned form / vector text), crop canvas and run offline OCR automatically
    if (!extracted.trim() && canvasRef.current) {
      const src = canvasRef.current;
      const sx = Math.max(0, Math.floor(minX * src.width));
      const sy = Math.max(0, Math.floor(minY * src.height));
      const sw = Math.max(8, Math.min(src.width - sx, Math.ceil((maxX - minX) * src.width)));
      const sh = Math.max(8, Math.min(src.height - sy, Math.ceil((maxY - minY) * src.height)));
      if (sw >= 8 && sh >= 8) {
        let cropCanvas: HTMLCanvasElement | null = null;
        try {
          setIsBoxOcrReading(true);
          const scaleFactor = sw < 280 || sh < 80 ? 2 : 1.5;
          const pad = 10;
          cropCanvas = document.createElement("canvas");
          cropCanvas.width = Math.round(sw * scaleFactor) + pad * 2;
          cropCanvas.height = Math.round(sh * scaleFactor) + pad * 2;
          const ctx = cropCanvas.getContext("2d");
          if (ctx) {
            ctx.fillStyle = "#FFFFFF";
            ctx.fillRect(0, 0, cropCanvas.width, cropCanvas.height);
            ctx.imageSmoothingEnabled = true;
            ctx.imageSmoothingQuality = "high";
            ctx.drawImage(
              src,
              sx,
              sy,
              sw,
              sh,
              pad,
              pad,
              Math.round(sw * scaleFactor),
              Math.round(sh * scaleFactor)
            );
            const ocrRes = await recognizeCanvasOfflineOcr(
              cropCanvas,
              cropCanvas.width,
              cropCanvas.height,
              1
            );
            const ocrText = (ocrRes.rawText || ocrRes.tokens.map((t) => t.text).join(" "))
              .replace(/\s+/g, " ")
              .trim();
            if (ocrText) {
              setCapturedBox((prev) =>
                prev && prev.page === boxNorm.page && prev.normX === boxNorm.normX && prev.normY === boxNorm.normY
                  ? { ...prev, text: ocrText, ocrUsed: true }
                  : prev
              );
            }
          }
        } catch {
          // Leave editable input empty if OCR worker unavailable
        } finally {
          if (cropCanvas) {
            cropCanvas.width = 0;
            cropCanvas.height = 0;
          }
          setIsBoxOcrReading(false);
        }
      }
    }
  };

  const handleApplyCapturedBox = (alsoRemember: boolean) => {
    if (!capturedBox || !capturedBox.targetKey) return;
    const targetField = currentExtraction?.fields.find((f) => f.key === capturedBox.targetKey);
    onUpdateFieldValue(capturedBox.targetKey, capturedBox.text, {
      page: capturedBox.page,
      normX: capturedBox.normX,
      normY: capturedBox.normY,
      normW: capturedBox.normW,
      normH: capturedBox.normH,
      matchedLine: capturedBox.text || "(custom box)",
    });
    if (alsoRemember && targetField) {
      onTeachField({
        ...targetField,
        value: capturedBox.text,
        sourceLabel: targetField.label,
        page: capturedBox.page,
        normX: capturedBox.normX,
        normY: capturedBox.normY,
        normW: capturedBox.normW,
        normH: capturedBox.normH,
      });
      onSaveBoxLayoutRect?.({
        fieldKey: targetField.key,
        fieldLabel: targetField.label,
        page: capturedBox.page,
        normX: capturedBox.normX,
        normY: capturedBox.normY,
        normW: capturedBox.normW,
        normH: capturedBox.normH,
      });
      setTaughtKeys((prev) => new Set(prev).add(targetField.key));
    }
    setPickingFieldKey(null);
    setCapturedBox(null);
    setBoxSelectMode(false);
  };

  // Stable refs + callbacks so typing in one field does not re-render unrelated memoized ExtractedFieldRow siblings
  const rowDepsRef = useRef({
    selectedFieldKeys,
    onChangeSelectedFieldKeys,
    onUpdateFieldValue,
    onTeachField,
    onTeachExcelRowMapping,
    onApplyFieldSuggestion,
    onDismissFieldSuggestion,
    currentPdf,
    pickingFieldKey,
  });
  rowDepsRef.current = {
    selectedFieldKeys,
    onChangeSelectedFieldKeys,
    onUpdateFieldValue,
    onTeachField,
    onTeachExcelRowMapping,
    onApplyFieldSuggestion,
    onDismissFieldSuggestion,
    currentPdf,
    pickingFieldKey,
  };

  const excelLockDepsRef = useRef({ lockedExcelCellRefs, onChangeLockedExcelCellRefs });
  excelLockDepsRef.current = { lockedExcelCellRefs, onChangeLockedExcelCellRefs };

  const handleToggleExcelLock = useCallback((cellRef: string) => {
    const { lockedExcelCellRefs: cur, onChangeLockedExcelCellRefs: onChange } =
      excelLockDepsRef.current;
    if (!onChange) return;
    const upper = cellRef.toUpperCase();
    const next = new Set(cur ?? []);
    if (next.has(upper)) next.delete(upper);
    else next.add(upper);
    onChange(next);
  }, []);

  const pdfExcludeDepsRef = useRef({ excludedPdfCellRefs, onChangeExcludedPdfCellRefs });
  pdfExcludeDepsRef.current = { excludedPdfCellRefs, onChangeExcludedPdfCellRefs };

  const handleTogglePdfExclude = useCallback((cellRef: string) => {
    const { excludedPdfCellRefs: cur, onChangeExcludedPdfCellRefs: onChange } =
      pdfExcludeDepsRef.current;
    if (!onChange) return;
    const upper = cellRef.toUpperCase();
    const next = new Set(cur ?? []);
    if (next.has(upper)) next.delete(upper);
    else next.add(upper);
    onChange(next);
  }, []);

  const handleToggleSelectField = useCallback((key: string) => {
    const { selectedFieldKeys: cur, onChangeSelectedFieldKeys: onChange } = rowDepsRef.current;
    const next = new Set(cur);
    if (next.has(key)) next.delete(key);
    else next.add(key);
    onChange(next);
  }, []);

  const IDENTITY_FIELD_KEYS = new Set([
    "title_of_account",
    "name_as_per_cnic",
    "father_husband_name",
    "mother_name",
    "identity_no",
    "cnic_issue_date",
    "cnic_expiry_date",
    "date_of_birth",
    "place_of_birth",
    "gender",
    "religion",
    "marital_status",
    "nationality",
    "mobile_no",
    "email_address",
    "present_address",
    "present_city",
    "permanent_address",
  ]);
  const ACCOUNT_FIELD_KEYS = new Set([
    "account_number",
    "cif_no",
    "title_of_account",
    "account_type",
    "currency",
    "opening_date",
    "branch",
    "opening_officer",
    "customer_type",
    "zakat_exempted",
    "cheque_book",
    "debit_card",
  ]);

  const handleQuickSelect = (
    mode: "all" | "excel" | "changes" | "blanks" | "core" | "identity" | "account" | "filled" | "none"
  ) => {
    if (!currentExtraction) return;
    if (mode === "none") {
      onChangeSelectedFieldKeys(new Set());
      onChangeExcludedPdfCellRefs?.(new Set());
      return;
    }
    if (mode === "all") {
      onChangeSelectedFieldKeys(new Set(currentExtraction.fields.map((f) => f.key)));
      onChangeExcludedPdfCellRefs?.(new Set());
      return;
    }
    if (mode === "changes" && excelOrderedFields.length > 0) {
      const next = new Set<string>();
      const nextExcluded = new Set<string>();
      for (const snap of excelOrderedFields) {
        if (packetType !== "remittance" && /^(remitter_|remittance_)/.test(snap.fieldKey)) continue;
        if (packetType !== "joint-minor-eos" && /^(funds_provider_|funds_from$)/.test(snap.fieldKey)) continue;
        const pdfVal = (currentExtraction.rowValues[snap.fieldKey] ?? "").trim();
        const excelVal = (snap.value ?? "").trim();
        if (!pdfVal) {
          nextExcluded.add(snap.cellRef.toUpperCase());
          continue;
        }
        const cmp = compareExcelAndPdfValues(snap.fieldKey, snap.header, excelVal, pdfVal);
        if (!cmp.isEquivalent) {
          next.add(snap.fieldKey);
        } else {
          nextExcluded.add(snap.cellRef.toUpperCase());
        }
      }
      onChangeSelectedFieldKeys(next);
      onChangeExcludedPdfCellRefs?.(nextExcluded);
      return;
    }
    if (mode === "blanks" && excelOrderedFields.length > 0) {
      const next = new Set<string>();
      const nextExcluded = new Set<string>();
      for (const snap of excelOrderedFields) {
        const pdfVal = (currentExtraction.rowValues[snap.fieldKey] ?? "").trim();
        const excelVal = (snap.value ?? "").trim();
        if (pdfVal && !excelVal) {
          next.add(snap.fieldKey);
        } else {
          nextExcluded.add(snap.cellRef.toUpperCase());
        }
      }
      onChangeSelectedFieldKeys(next);
      onChangeExcludedPdfCellRefs?.(nextExcluded);
      return;
    }
    if (mode === "excel" && (excelOrderedFields.length > 0 || (excelMappedKeys && excelMappedKeys.size > 0))) {
      const excelKeySet = new Set<string>(excelOrderedFields.map((s) => s.fieldKey));
      if (excelMappedKeys) excelMappedKeys.forEach((k) => excelKeySet.add(k));
      onChangeSelectedFieldKeys(
        new Set(
          currentExtraction.fields
            .filter((f) => f.value.trim() !== "" && excelKeySet.has(f.key))
            .map((f) => f.key)
        )
      );
      onChangeExcludedPdfCellRefs?.(new Set());
      return;
    }
    if (mode === "filled") {
      onChangeSelectedFieldKeys(
        new Set(currentExtraction.fields.filter((f) => f.value.trim() !== "").map((f) => f.key))
      );
      onChangeExcludedPdfCellRefs?.(new Set());
      return;
    }
    const targetSet =
      mode === "identity"
        ? IDENTITY_FIELD_KEYS
        : mode === "account"
        ? ACCOUNT_FIELD_KEYS
        : CORE_BANKING_KEYS;
    const matched = currentExtraction.fields
      .filter((f) => targetSet.has(f.key))
      .map((f) => f.key);
    onChangeSelectedFieldKeys(new Set(matched));
    onChangeExcludedPdfCellRefs?.(new Set());
  };

  const handleStartPicking = useCallback((fieldKey: string) => {
    setGuidedTeachStep("idle");
    setDraftTeach(null);
    if (rowDepsRef.current.pickingFieldKey === fieldKey) {
      setPickingFieldKey(null);
    } else {
      const pdf = rowDepsRef.current.currentPdf;
      setPickingFieldKey(fieldKey);
      setLeftTab(pdf && pdf.pairs.length > 0 ? "pairs" : "text");
    }
  }, []);

  const handleRememberClick = useCallback((field: ExtractedFieldValue) => {
    rowDepsRef.current.onTeachField(field);
    setTaughtKeys((prev) => new Set(prev).add(field.key));
  }, []);

  const handleRowFocusField = useCallback((_field: ExtractedFieldValue) => {
    // Do NOT force-enable the Eye highlight box when focusing an input;
    // highlight visibility is controlled exclusively by the Eye toggle button.
  }, []);

  const handleRowChangeValue = useCallback((fieldKey: string, val: string) => {
    rowDepsRef.current.onUpdateFieldValue(fieldKey, val);
  }, []);

  const handleRowHighlight = useCallback((field: ExtractedFieldValue) => {
    setHighlightField((prev) => {
      if (prev?.key === field.key) {
        return null;
      }
      if (field.page) setPageNumber(field.page);
      setLeftTab("preview");
      return field;
    });
  }, []);

  const handleRowDrawBox = useCallback((field: ExtractedFieldValue) => {
    setLeftTab("preview");
    setPickingFieldKey(field.key);
    setBoxSelectMode(true);
    setCapturedBox(null);
    setDragBoxStart(null);
    setDragBoxCurr(null);
    if (field.page) setPageNumber(field.page);
  }, []);

  const handleRowApplySuggestion = useCallback((key: string) => {
    rowDepsRef.current.onApplyFieldSuggestion(key);
  }, []);

  const handleRowDismissSuggestion = useCallback((key: string) => {
    rowDepsRef.current.onDismissFieldSuggestion(key);
  }, []);

  const handleTeachExcelRowMappingCb = useCallback(
    (
      fieldKey: string,
      sourceLabel: string,
      value: string,
      meta?: {
        section?: string;
        occurrence?: number;
        page?: number;
        normX?: number;
        normY?: number;
        normW?: number;
        normH?: number;
      }
    ) => {
      if (rowDepsRef.current.onTeachExcelRowMapping) {
        rowDepsRef.current.onTeachExcelRowMapping(fieldKey, sourceLabel, value, meta);
      } else {
        rowDepsRef.current.onUpdateFieldValue(fieldKey, value, {
          sourceLabel,
          section: meta?.section,
          occurrence: meta?.occurrence,
          page: meta?.page,
          normX: meta?.normX,
          normY: meta?.normY,
          normW: meta?.normW,
          normH: meta?.normH,
        });
      }
    },
    []
  );

  const handleStartTargetedGuidedTeach = useCallback(
    (fieldKey: string, excelHeader?: string, cellRef?: string) => {
      setPickingFieldKey(null);
      setDraftTeach({
        sourceLabel: "",
        value: "",
        targetFieldKey: fieldKey,
        targetExcelHeader: excelHeader,
        targetCellRef: cellRef,
      });
      setGuidedTeachStep("pick-label");
      const pdf = rowDepsRef.current.currentPdf;
      setLeftTab(pdf && pdf.pairs.length > 0 ? "pairs" : "preview");
    },
    []
  );

  const filteredPairs = useMemo(() => {
    if (!currentPdf) return [];
    const q = textFilter.trim().toLowerCase();
    if (!q) return currentPdf.pairs;
    return currentPdf.pairs.filter(
      (p) =>
        p.label.toLowerCase().includes(q) ||
        p.value.toLowerCase().includes(q) ||
        p.section.toLowerCase().includes(q)
    );
  }, [currentPdf, textFilter]);

  const sourceLinePool = useMemo(
    () =>
      currentPdf && (columnFilter !== "all" || currentPdf.hasSideBySideColumns)
        ? currentPdf.segments
        : currentPdf?.lines ?? [],
    [currentPdf, columnFilter]
  );

  const filteredLines = useMemo(() => {
    const q = textFilter.trim().toLowerCase();
    if (columnFilter === "all" && !q) return sourceLinePool;
    return sourceLinePool.filter((line) => {
      if (columnFilter !== "all" && line.column !== columnFilter) return false;
      if (!q) return true;
      return line.text.toLowerCase().includes(q);
    });
  }, [sourceLinePool, columnFilter, textFilter]);

  const hasReadableText = Boolean(
    currentPdf && (currentPdf.hasTextLayer || (currentPdf.ocrUsed && currentPdf.lines.length > 0))
  );

  const currentIssues = useMemo(() => {
    if (!currentExtraction || !currentPdf) return [];
    return validateExtractedFields(
      currentExtraction.fields,
      activeTemplate,
      hasReadableText
    );
  }, [currentExtraction, currentPdf, activeTemplate, hasReadableText]);

  const issueFieldKeys = useMemo(() => {
    const set = new Set<string>();
    for (const iss of currentIssues) {
      if (iss.fieldKey !== "_document") set.add(iss.fieldKey);
    }
    return set;
  }, [currentIssues]);

  const issuesByField = useMemo(() => {
    const map = new Map<string, typeof currentIssues>();
    for (const iss of currentIssues) {
      const list = map.get(iss.fieldKey) || [];
      list.push(iss);
      map.set(iss.fieldKey, list);
    }
    return map;
  }, [currentIssues]);

  const { errCount, warnCount } = useMemo(() => {
    let errors = 0;
    let warnings = 0;
    for (const iss of currentIssues) {
      if (iss.severity === "error") errors += 1;
      else if (iss.severity === "warning") warnings += 1;
    }
    return { errCount: errors, warnCount: warnings };
  }, [currentIssues]);

  const { excelComparisonRows, remainingPdfFields, unmappedPdfPairs } = useMemo(() => {
    if (!currentExtraction) {
      return {
        excelComparisonRows: [] as { snap: ExcelDataCellSnapshot; field: ExtractedFieldValue }[],
        remainingPdfFields: [] as ExtractedFieldValue[],
        unmappedPdfPairs: [] as {
          id?: string;
          label: string;
          value: string;
          section: string;
          page: number;
          normX?: number;
          normY?: number;
          normW?: number;
          normH?: number;
        }[],
      };
    }
    const fieldByKey = new Map<string, ExtractedFieldValue>();
    const coveredLabelValues = new Set<string>();
    const normTok = (s: string) => s.replace(/\s+/g, " ").trim().toLowerCase();
    for (const f of currentExtraction.fields) {
      fieldByKey.set(f.key, f);
      const valNorm = normTok(f.value);
      if (valNorm) {
        if (f.sourceLabel) coveredLabelValues.add(`${normTok(f.sourceLabel)}||${valNorm}`);
        if (f.label) coveredLabelValues.add(`${normTok(f.label)}||${valNorm}`);
      }
    }
    const usedKeys = new Set<string>();
    const rows: { snap: ExcelDataCellSnapshot; field: ExtractedFieldValue }[] = [];
    for (const snap of excelOrderedFields) {
      usedKeys.add(snap.fieldKey);
      const existingField = fieldByKey.get(snap.fieldKey);
      const baseField: ExtractedFieldValue = existingField ?? {
        fieldId: `excel-slot-${snap.cellRef}-${snap.fieldKey}`,
        key: snap.fieldKey,
        label: snap.header,
        type: "text",
        value: currentExtraction.rowValues[snap.fieldKey] ?? "",
        originalValue: currentExtraction.rowValues[snap.fieldKey] ?? "",
        source: currentExtraction.rowValues[snap.fieldKey] ? "heuristic" : "missing",
      };
      const compatible = isPdfMatchCompatibleWithExcelRow(snap, baseField);
      const sanitizedField: ExtractedFieldValue = compatible
        ? baseField
        : {
            ...baseField,
            value: "",
            originalValue: "",
            source: "missing",
            sourceLabel: undefined,
            section: undefined,
            matchedLine: undefined,
            page: undefined,
            confidence: 0,
            aiReason: "Not in PDF (kept blank instead of cross-entity mismatch)",
          };
      rows.push({ snap, field: sanitizedField });
    }
    const remaining = currentExtraction.fields.filter((f) => !usedKeys.has(f.key));

    const extraPairs: {
      id?: string;
      label: string;
      value: string;
      section: string;
      page: number;
      normX?: number;
      normY?: number;
      normW?: number;
      normH?: number;
    }[] = [];
    const seenExtra = new Set<string>();
    for (const p of currentPdf?.pairs ?? []) {
      const lbl = (p.label || "").trim();
      const val = (p.value || "").trim();
      if (!lbl || !val) continue;
      const sig = `${normTok(lbl)}||${normTok(val)}`;
      if (coveredLabelValues.has(sig) || seenExtra.has(sig)) continue;
      seenExtra.add(sig);
      extraPairs.push({
        id: p.id,
        label: lbl,
        value: val,
        section: p.section || "",
        page: p.page,
        normX: p.normX,
        normY: p.normY,
        normW: p.normW,
        normH: p.normH,
      });
    }

    return { excelComparisonRows: rows, remainingPdfFields: remaining, unmappedPdfPairs: extraPairs };
  }, [currentExtraction, excelOrderedFields, currentPdf]);

  const fieldKeyRowCounts = useMemo(() => {
    const counts = new Map<string, number>();
    for (const row of excelComparisonRows) {
      counts.set(row.field.key, (counts.get(row.field.key) ?? 0) + 1);
    }
    return counts;
  }, [excelComparisonRows]);

  const hasRemittanceDataInPdf = useMemo(() => {
    if (!currentExtraction) return false;
    return currentExtraction.fields.some(
      (f) => /^(remitter_|remittance_)/.test(f.key) && f.value.trim() !== ""
    );
  }, [currentExtraction]);

  const hasFundsProviderDataInPdf = useMemo(() => {
    if (!currentExtraction) return false;
    return currentExtraction.fields.some(
      (f) => /^(funds_provider_|funds_from$)/.test(f.key) && f.value.trim() !== ""
    );
  }, [currentExtraction]);

  const handleAutoSelectByAccountType = useCallback(() => {
    const nextSelected = new Set<string>();
    const nextLocks = new Set(lockedExcelCellRefs ?? []);
    for (const row of excelComparisonRows) {
      const ref = row.snap.cellRef.toUpperCase();
      const isRequired = isFieldRequiredForAccountType(row.field.key, row.snap.header, packetType, {
        hasRemittanceDataInPdf,
        hasFundsProviderDataInPdf,
        excelValue: row.snap.value,
      });
      const pdfVal = row.field.value.trim();
      if (!isRequired || !pdfVal) {
        nextLocks.add(ref);
        continue;
      }
      const cmp = compareExcelAndPdfValues(row.field.key, row.snap.header, row.snap.value, pdfVal);
      if (cmp.isEquivalent) {
        nextLocks.add(ref);
      } else {
        nextLocks.delete(ref);
        nextSelected.add(row.field.key);
      }
    }
    onChangeSelectedFieldKeys(nextSelected);
    onChangeExcludedPdfCellRefs?.(new Set());
    onChangeLockedExcelCellRefs?.(nextLocks);
  }, [
    excelComparisonRows,
    packetType,
    hasRemittanceDataInPdf,
    hasFundsProviderDataInPdf,
    lockedExcelCellRefs,
    onChangeSelectedFieldKeys,
    onChangeExcludedPdfCellRefs,
    onChangeLockedExcelCellRefs,
  ]);

  const remapFieldOptions = useMemo(() => {
    const seen = new Set<string>();
    const opts: { key: string; label: string }[] = [];
    for (const f of activeTemplate.fields) {
      if (seen.has(f.key)) continue;
      seen.add(f.key);
      opts.push({ key: f.key, label: f.label });
    }
    const extras: [string, string][] = [
      ["alternate_mobile_no", "Other / Alternate Phone"],
      ["residence_phone", "Residence / Landline Phone"],
      ["office_phone", "Office Phone"],
      ["mandate_of_account", "Mandate of Account"],
      ["remitter_name", "Remitter Name"],
      ["remitter_cnic", "Remitter CNIC"],
      ["remitter_address", "Remitter Address"],
      ["remitter_relationship", "Remitter Relationship"],
      ["remitter_country", "Remitter Country"],
      ["remitter_contact", "Remitter Contact"],
      ["funds_provider_name", "Funds Provider Name"],
      ["funds_provider_cnic", "Funds Provider CNIC"],
      ["funds_provider_father_name", "Funds Provider Father Name"],
      ["funds_provider_address", "Funds Provider Address"],
      ["funds_provider_mobile", "Funds Provider Mobile"],
      ["funds_provider_capacity", "In Capacity Of"],
      ["funds_from", "Funds From"],
      ["next_of_kin_relation", "Next of Kin Relation"],
      ["next_of_kin_address", "Next of Kin Address"],
      ["present_address_1", "Address Line 1"],
      ["present_address_2", "Address Line 2"],
      ["branch_code", "Branch Code"],
      ["branch_name", "Branch Name"],
    ];
    for (const [k, l] of extras) {
      if (!seen.has(k)) {
        seen.add(k);
        opts.push({ key: k, label: l });
      }
    }
    return opts;
  }, [activeTemplate.fields]);

  const visibleFields = useMemo(() => {
    if (!currentExtraction) return [];
    if (fieldFilter === "excel") {
      if (excelOrderedFields.length > 0) {
        const rankMap = new Map<string, number>();
        excelOrderedFields.forEach((snap, idx) => {
          if (!rankMap.has(snap.fieldKey)) rankMap.set(snap.fieldKey, idx);
        });
        const matched = currentExtraction.fields.filter(
          (f) => rankMap.has(f.key) || Boolean(excelMappedKeys?.has(f.key))
        );
        if (matched.length > 0) {
          return [...matched].sort(
            (a, b) => (rankMap.get(a.key) ?? 9999) - (rankMap.get(b.key) ?? 9999)
          );
        }
      }
      if (excelMappedKeys && excelMappedKeys.size > 0) {
        return currentExtraction.fields.filter((f) => excelMappedKeys.has(f.key));
      }
    }
    if (fieldFilter === "core") return currentExtraction.fields.filter((f) => CORE_BANKING_KEYS.has(f.key));
    if (fieldFilter === "filled") return currentExtraction.fields.filter((f) => f.value.trim() !== "");
    if (fieldFilter === "blank") return currentExtraction.fields.filter((f) => f.value.trim() === "");
    if (fieldFilter === "issues") return currentExtraction.fields.filter((f) => issueFieldKeys.has(f.key));
    return currentExtraction.fields;
  }, [currentExtraction, fieldFilter, issueFieldKeys, excelOrderedFields, excelMappedKeys]);

  const handleCopyFieldValue = useCallback(async (fieldKey: string, val: string) => {
    if (!val.trim()) return;
    try {
      await navigator.clipboard.writeText(val);
      setCopiedFieldKey(fieldKey);
      window.setTimeout(() => {
        setCopiedFieldKey((prev) => (prev === fieldKey ? null : prev));
      }, 1200);
    } catch {
      // Clipboard unavailable
    }
  }, []);

  const handleCopySummary = async () => {
    if (!currentExtraction || !currentPdf) return;
    const lines = [
      `SheetBridge Verification Summary — ${currentPdf.fileName}`,
      `Template: ${activeTemplate.name} | Role: ${applicantRole}`,
      "",
      ...currentExtraction.fields
        .filter((f) => f.value.trim() !== "" && selectedFieldKeys.has(f.key))
        .map((f) => `${f.label}: ${f.value}`),
    ];
    try {
      await navigator.clipboard.writeText(lines.join("\n"));
      setCopiedSummary(true);
      window.setTimeout(() => setCopiedSummary(false), 1600);
    } catch {
      // Clipboard unavailable
    }
  };

  const isAnyPickMode = Boolean(pickingFieldKey) || guidedTeachStep === "pick-label" || guidedTeachStep === "pick-value";

  const matchedCount = currentExtraction
    ? currentExtraction.fields.filter((f) => f.value.trim() !== "").length
    : 0;
  const totalFieldCount = currentExtraction ? currentExtraction.fields.length : activeTemplate.fields.length;

  return (
    <div className="space-y-4">
      {/* Clean Top Command Bar & Drop Zone */}
      <div
        onDragOver={(e) => {
          e.preventDefault();
          setIsDragging(true);
        }}
        onDragLeave={() => setIsDragging(false)}
        onDrop={handleDrop}
        className={`sb-surface transition-all overflow-hidden ${
          isDragging ? "!border-[#0C6B41] !bg-[#EFF9F4] ring-2 ring-[#0C6B41]/20" : ""
        }`}
      >
        <div className="px-5 py-3.5 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div className="flex items-center gap-3.5 min-w-0">
            <div className="w-10 h-10 rounded-xl bg-gradient-to-b from-[#EFF9F4] to-[#E1F3EA] border border-[#CBE7D8] text-[#0C6B41] flex items-center justify-center shrink-0">
              <Upload className="w-5 h-5" aria-hidden="true" />
            </div>
            <div className="min-w-0">
              <h2 className="text-[15px] font-semibold text-[#0F172A]">
                Extract PDF Documents
              </h2>
              <p className="text-xs text-[#64748B] truncate">
                Drop English, Urdu, or scanned PDFs · All processing stays offline on this device
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <input
              ref={fileInputRef}
              type="file"
              accept="application/pdf,.pdf"
              multiple
              className="hidden"
              onChange={(e) => {
                if (e.target.files && e.target.files.length > 0) {
                  onFilesSelected(e.target.files);
                  e.target.value = "";
                }
              }}
            />
            <input
              ref={workbookFileInputRef}
              type="file"
              accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
              className="hidden"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file && onUploadWorkbook) {
                  onUploadWorkbook(file);
                  e.target.value = "";
                }
              }}
            />
            {onUploadWorkbook && (
              <div className="sb-btn-group">
                {workbookProfiles.length > 0 && onSelectWorkbook && (
                  <select
                    value={activeWorkbook?.id || ""}
                    onChange={(e) => onSelectWorkbook(e.target.value)}
                    aria-label="Saved Excel workbook"
                    title="Choose a saved .xlsx workbook (stored once offline so you can reuse it repeatedly across PDFs)"
                    className="!border-0 !bg-transparent !text-xs !font-medium !px-2.5 !py-1.5 max-w-[190px] text-[#0F172A] focus:outline-none"
                  >
                    {workbookProfiles.map((wb) => (
                      <option key={wb.id} value={wb.id}>
                        {wb.fileName}
                      </option>
                    ))}
                  </select>
                )}
                <button
                  type="button"
                  onClick={() => workbookFileInputRef.current?.click()}
                  title="Choose your .xlsx Excel workbook containing a Data sheet (saved once in offline vault for repeated reuse)"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                  <span>{activeWorkbook ? "Change .xlsx" : "Choose .xlsx"}</span>
                </button>
              </div>
            )}
            <div className="sb-btn-group">
              {rowCount > 0 && (
                <button
                  type="button"
                  onClick={onOpenSheet}
                  title="Jump to Master Sheet to view, search, edit, or export all collected customer rows."
                >
                  <FileSpreadsheet className="w-3.5 h-3.5 text-[#64748B]" aria-hidden="true" />
                  <span>Sheet ({rowCount})</span>
                </button>
              )}
              <button
                type="button"
                onClick={() => setShowAiDrawer(true)}
                title="Open offline Mini AI settings to toggle smart context matching and manage your custom PDF label synonyms."
                data-accent="true"
              >
                <SlidersHorizontal className="w-3.5 h-3.5" aria-hidden="true" />
                <span>AI Settings</span>
              </button>
            </div>
            <span className="sb-divider hidden sm:inline-block" aria-hidden="true" />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              disabled={isProcessing}
              title="Pick one or multiple PDF forms (digital or scanned English/Urdu) to extract fields offline."
              className="sb-btn-primary"
            >
              <Upload className="w-3.5 h-3.5" aria-hidden="true" />
              <span>{isProcessing ? "Reading PDF..." : "Select PDF"}</span>
            </button>
          </div>
        </div>

        {/* Group 1: Document & Packet Setup */}
        <div className="px-5 py-3 border-t border-[#EBF0F5] bg-[#F8FAFC] grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-3 items-end">
          <label className="block space-y-1 min-w-0">
            <span className="sb-toolbar-label block">Batch Mode</span>
            <select
              value={jointPacketMode}
              onChange={(e) => {
                const next = e.target.value as JointAccountMode;
                onChangeJointPacketMode(next);
                if (next === "joint-minor-eos") onChangePacketType("joint-minor-eos");
              }}
              aria-label="Batch mode"
              className="sb-select w-full"
            >
              <option value="single">Single Applicant</option>
              <option value="joint-dependent">Joint / Dependent</option>
              <option value="joint-minor-eos">Joint Minor (E/S)</option>
            </select>
          </label>

          <label className="block space-y-1 min-w-0">
            <span className="sb-toolbar-label block">Account Type</span>
            <select
              value={packetType}
              onChange={(e) => onChangePacketType(e.target.value as AccountPacketType)}
              aria-label="Account type"
              className="sb-select w-full"
            >
              {(["asaan", "business", "salaried", "remittance", "joint-minor-eos"] as AccountPacketType[]).map(
                (typeKey) => (
                  <option key={typeKey} value={typeKey}>
                    {ACCOUNT_PACKET_LABELS[typeKey]}
                  </option>
                )
              )}
            </select>
          </label>

          <div className="space-y-1 min-w-0">
            <span className="sb-toolbar-label block">Account Category</span>
            <div className="sb-seg w-full">
              {(["auto", "current", "saving"] as AccountCategory[]).map((cat) => (
                <button
                  key={cat}
                  type="button"
                  data-active={accountCategory === cat ? "true" : "false"}
                  onClick={() => onChangeAccountCategory(cat)}
                  title={
                    cat === "auto"
                      ? "Automatically choose Current or Saving KFS rules by reading the PDF content."
                      : cat === "current"
                      ? "Apply Current Account KFS form rules for this extraction and export."
                      : "Apply Saving Account KFS form rules for this extraction and export."
                  }
                  className="sb-seg-btn flex-1 capitalize"
                >
                  {cat}
                </button>
              ))}
            </div>
          </div>

          <label className="block space-y-1 min-w-0">
            <span className="sb-toolbar-label block">Template</span>
            <select
              value={activeTemplate.id}
              onChange={(e) => onSelectTemplate(e.target.value)}
              aria-label="Sheet template"
              className="sb-select w-full"
            >
              {templates.map((t) => (
                <option key={t.id} value={t.id}>
                  {t.id === activeTemplate.id && activeWorkbookName
                    ? `${activeWorkbookName} (${t.fields.length} cols)`
                    : `${t.name} (${t.fields.length} cols)`}
                </option>
              ))}
            </select>
          </label>
        </div>

        {/* Group 2: Packet Flags & Automation Options */}
        <div className="px-5 py-2.5 border-t border-[#EBF0F5] bg-white flex flex-wrap items-center justify-between gap-3 text-[11px]">
          <div className="flex flex-wrap items-center gap-2.5">
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="sb-toolbar-label mr-0.5">Packet</span>
              {(
                [
                  {
                    active: packetFlags.signDiffer,
                    label: "Sign Differ",
                    tip: "Include the Signature Difference undertaking form when the customer's signature differs from CNIC.",
                    onClick: () =>
                      onChangePacketFlags({ ...packetFlags, signDiffer: !packetFlags.signDiffer }),
                  },
                  {
                    active: packetFlags.naSignDeclaration,
                    label: "N/A Sign Decl.",
                    tip: "Include the N/A Signature Declaration form when applicable.",
                    onClick: () =>
                      onChangePacketFlags({
                        ...packetFlags,
                        naSignDeclaration: !packetFlags.naSignDeclaration,
                      }),
                  },
                ] as const
              ).map((opt) => (
                <button
                  key={opt.label}
                  type="button"
                  aria-pressed={opt.active}
                  title={opt.tip}
                  onClick={opt.onClick}
                  className="sb-toggle"
                >
                  {opt.active && <Check className="w-3 h-3 shrink-0" aria-hidden="true" />}
                  <span>{opt.label}</span>
                </button>
              ))}
            </div>

            <span className="sb-divider hidden sm:inline-block" aria-hidden="true" />

            <div className="flex flex-wrap items-center gap-1.5">
              <span className="sb-toolbar-label mr-0.5">Auto</span>
              {(
                [
                  {
                    active: autoDetectTemplate,
                    label: "Auto-detect template",
                    tip: "Automatically pick the best matching template whenever you drop a PDF.",
                    onClick: () => onToggleAutoDetect(!autoDetectTemplate),
                  },
                  {
                    active: autoAppendRows,
                    label: "Auto-add on drop",
                    tip: "Automatically append extracted rows to Master Sheet right after reading a dropped PDF.",
                    onClick: () => onToggleAutoAppend(!autoAppendRows),
                  },
                ] as const
              ).map((opt) => (
                <button
                  key={opt.label}
                  type="button"
                  aria-pressed={opt.active}
                  title={opt.tip}
                  onClick={opt.onClick}
                  className="sb-toggle"
                >
                  {opt.active && <Check className="w-3 h-3 shrink-0" aria-hidden="true" />}
                  <span>{opt.label}</span>
                </button>
              ))}
            </div>
          </div>

          <div className="flex items-center gap-2 text-[#64748B] tabular-nums">
            {Boolean(excelSyncedColCount) && (
              <>
                <span className="text-[#0C6B41] font-medium">
                  {excelSyncedColCount} Excel cols synced
                </span>
                <span aria-hidden="true">·</span>
              </>
            )}
            <span>{learnedCount + customSynonyms.length} rules</span>
            <span aria-hidden="true">·</span>
            <span>{rowCount} {rowCount === 1 ? "row" : "rows"}</span>
          </div>
        </div>
      </div>

      {/* Notices */}
      {lastError && (
        <div className="flex items-center justify-between gap-2.5 px-4 py-2.5 text-xs text-[#991B1B] bg-[#FEF2F2] border border-[#FECACA] rounded-md animate-fade-in">
          <span className="flex items-center gap-2.5 min-w-0">
            <AlertTriangle className="w-4 h-4 shrink-0" aria-hidden="true" />
            <span className="break-words">{lastError}</span>
          </span>
          {onDismissError && (
            <button
              type="button"
              onClick={onDismissError}
              title="Close this error banner."
              aria-label="Dismiss error"
              className="p-0.5 text-[#991B1B]/70 hover:text-[#991B1B] shrink-0"
            >
              <X className="w-3.5 h-3.5" aria-hidden="true" />
            </button>
          )}
        </div>
      )}

      {batchNotice && (
        <div className="flex items-center justify-between gap-3 px-4 py-2.5 text-xs text-[#14532D] bg-[#F0FDF4] border border-[#CBEAD9] rounded-md animate-fade-in">
          <span className="flex items-center gap-2 min-w-0">
            <Check className="w-4 h-4 shrink-0" aria-hidden="true" />
            <span className="break-words">{batchNotice}</span>
          </span>
          <div className="flex items-center gap-2.5 shrink-0">
            {canUndoLearn && onUndoLastLearn && (
              <button
                type="button"
                onClick={onUndoLastLearn}
                title="Remove the most recently saved label mapping from offline memory."
                className="font-semibold text-[#0F172A] hover:underline whitespace-nowrap"
              >
                Undo learn
              </button>
            )}
            <button
              type="button"
              onClick={onOpenSheet}
              title="Open Master Sheet to review the newly added or updated row."
              className="font-semibold text-[#0C6B41] hover:underline whitespace-nowrap"
            >
              View Sheet
            </button>
            {onDismissNotice && (
              <button
                type="button"
                onClick={onDismissNotice}
                title="Close this confirmation notice."
                aria-label="Dismiss notice"
                className="p-0.5 text-[#14532D]/70 hover:text-[#14532D]"
              >
                <X className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            )}
          </div>
        </div>
      )}

      {/* Compare Panel (works for Active Excel Data Sheet vs PDF, and matched Master Sheet Row vs PDF) */}
      {currentPdf && currentExtraction && showCompare && (excelOrderedFields.length > 0 || matchedExisting) && (
        <CompareUpdatePanel
          template={activeTemplate}
          existingRow={matchedExisting?.row ?? null}
          matchedBy={matchedExisting?.matchedBy}
          incomingValues={currentExtraction.rowValues}
          extractedFields={currentExtraction.fields}
          sourceFileName={currentPdf.fileName}
          excelOrderedFields={excelOrderedFields}
          excelMasterSheetName={activeWorkbook?.masterSheetName}
          workbookName={activeWorkbookName}
          selectedFieldKeys={selectedFieldKeys}
          onApplyExcelSelection={(nextKeys, alsoFill) => {
            onChangeSelectedFieldKeys(nextKeys);
            setShowCompare(false);
            if (alsoFill) {
              onFillActiveWorkbook?.(nextKeys);
            }
          }}
          onApplyUpdate={
            matchedExisting
              ? (keys) => {
                  onUpdateExistingRow(matchedExisting.row.id, keys);
                  setShowCompare(false);
                }
              : undefined
          }
          onAddAsNewRow={
            matchedExisting
              ? () => {
                  onCommitCurrentRow();
                  setShowCompare(false);
                }
              : undefined
          }
          onCancel={() => setShowCompare(false)}
        />
      )}

      {/* Clean Self-Explanatory Empty State */}
      {!currentPdf && (
        <div className="sb-surface px-8 py-14">
          <div className="max-w-2xl mx-auto text-center">
            <div className="w-12 h-12 mx-auto rounded-xl bg-gradient-to-b from-[#EFF9F4] to-[#E1F3EA] border border-[#CBE7D8] text-[#0C6B41] flex items-center justify-center">
              <FileText className="w-6 h-6" aria-hidden="true" />
            </div>
            <h3 className="mt-4 text-lg font-semibold text-[#0F172A]">
              Drop a PDF to start filling your Excel sheet
            </h3>
            <p className="mt-2 text-sm text-[#64748B] leading-relaxed">
              Reads 2-column and 4-column banking forms, applications, invoices, and bilingual English/Urdu scans completely offline.
            </p>
            <div className="mt-6 flex flex-wrap items-center justify-center gap-2.5">
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                title="Browse your computer for one or more PDF forms to extract offline."
                className="sb-btn-primary sb-btn-primary-lg"
              >
                <Upload className="w-4 h-4" aria-hidden="true" />
                <span>Choose PDF file</span>
              </button>
            </div>
          </div>

          <div className="mt-10 pt-8 border-t border-[#EEF2F6] max-w-3xl mx-auto grid grid-cols-1 sm:grid-cols-3 gap-6 text-left">
            <div>
              <p className="text-xs font-semibold text-[#0C6B41] tabular-nums">01</p>
              <h4 className="mt-1 text-sm font-semibold text-[#0F172A]">Load PDF form</h4>
              <p className="mt-1 text-xs text-[#64748B] leading-relaxed">
                Drop single or multiple PDFs. Select Single, Joint, or Account Type right above.
              </p>
            </div>
            <div>
              <p className="text-xs font-semibold text-[#0C6B41] tabular-nums">02</p>
              <h4 className="mt-1 text-sm font-semibold text-[#0F172A]">Verify &amp; teach</h4>
              <p className="mt-1 text-xs text-[#64748B] leading-relaxed">
                Review extracted values side-by-side with the PDF page and save any correction once.
              </p>
            </div>
            <div>
              <p className="text-xs font-semibold text-[#0C6B41] tabular-nums">03</p>
              <h4 className="mt-1 text-sm font-semibold text-[#0F172A]">Fill Excel &amp; print</h4>
              <p className="mt-1 text-xs text-[#64748B] leading-relaxed">
                Transfer checked fields into Master Data or export ready-to-print form PDFs.
              </p>
            </div>
          </div>
        </div>
      )}

      {/* Main Full-Width Freestyle Resizable Split Workspace */}
      {currentPdf && currentExtraction && (
        <div>
        <div
          ref={splitContainerRef}
          className="flex flex-col lg:flex-row gap-3 lg:gap-0 items-stretch w-full"
          style={isSplitDesktop ? { height: `${splitLayout.panelHeight}px` } : undefined}
        >
          {/* Left Panel: Structured Form Pairs / Page View / Raw Lines */}
          {!(leftCollapsed && isSplitDesktop) && (
          <div
            className="bg-white border border-[#E2E8F0] rounded-xl flex flex-col min-w-0 min-h-[460px] h-[72vh] lg:h-auto lg:min-h-0 overflow-hidden shrink-0"
            style={isSplitDesktop ? { width: `${splitLayout.leftPct}%` } : undefined}
          >
            <div className="px-4 py-3 border-b border-[#ECEFF4] flex flex-wrap items-center justify-between gap-2">
              <div className="min-w-0">
                <p className="text-xs font-semibold text-[#0F172A] truncate">
                  {currentPdf.fileName}
                </p>
                <p className="text-[11px] text-[#64748B] tabular-nums">
                  {currentPdf.pairs.length} form pairs
                  <span className="mx-1.5" aria-hidden="true">·</span>
                  {currentPdf.pageCount}p
                  {currentPdf.hasLegacyEncodedUrdu ? " · Urdu subtitles skipped" : ""}
                </p>
              </div>

              <div className="flex items-center gap-0.5 p-0.5 bg-[#F1F5F9] rounded-md shrink-0">
                {(["pairs", "preview", "text"] as const).map((tabId) => (
                  <button
                    key={tabId}
                    type="button"
                    onClick={() => setLeftTab(tabId)}
                    title={
                      tabId === "pairs"
                        ? "View structured Label → Value pairs detected inside the PDF. Click any pair when teaching a field."
                        : tabId === "preview"
                        ? "View the visual PDF page with field highlight boxes and Draw Box OCR selection."
                        : "View raw extracted text lines in reading order — helpful for multi-column or messy scans."
                    }
                    className={`px-2.5 py-1 text-[11px] font-medium rounded transition-colors whitespace-nowrap ${
                      leftTab === tabId
                        ? "bg-white text-[#0F172A] shadow-sm"
                        : "text-[#475569] hover:text-[#0F172A]"
                    }`}
                  >
                    {tabId === "pairs" ? "Form Pairs" : tabId === "preview" ? "Page" : "Lines"}
                  </button>
                ))}
              </div>
            </div>

            {currentPdf.ocrUsed ? (
              <div className="mx-4 mt-3 px-3 py-2 text-xs text-[#14532D] bg-[#F0F9F4] border border-[#CBEAD9] rounded-md flex items-center justify-between gap-2">
                <span>
                  Scanned PDF · Offline EN+UR OCR
                  {typeof currentPdf.ocrConfidence === "number" && (
                    <span className="ml-1.5 font-mono tabular-nums text-[#0C6B41]">
                      ({currentPdf.ocrConfidence}% avg confidence)
                    </span>
                  )}
                </span>
                <span className="text-[11px] text-[#64748B] shrink-0">Blank cells stay blank</span>
              </div>
            ) : (
              !currentPdf.hasTextLayer && (
                <div className="mx-4 mt-3 px-3 py-2 text-xs text-[#92400E] bg-[#FFFBEB] border border-[#FDE68A] rounded-md flex items-start gap-2">
                  <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" aria-hidden="true" />
                  <span>
                    No selectable text or clear scanned characters were found on this page — verify or enter fields manually.
                  </span>
                </div>
              )
            )}

            {pickingFieldKey && (
              <div className="mx-4 mt-3 flex items-center justify-between text-xs text-[#0C6B41] bg-[#EDF7F2] px-3 py-2 rounded-md">
                <span>
                  Click any {leftTab === "preview" ? "highlighted PDF region" : leftTab === "pairs" ? "pair" : "line"} below to teach{" "}
                  <strong>
                    {activeTemplate.fields.find((f) => f.key === pickingFieldKey)?.label}
                  </strong>
                </span>
                <button
                  type="button"
                  onClick={() => setPickingFieldKey(null)}
                  title="Stop teaching this field and return to normal browsing."
                  className="font-semibold hover:underline"
                >
                  Cancel
                </button>
              </div>
            )}

            {(guidedTeachStep === "pick-label" || guidedTeachStep === "pick-value") && (
              <div className="mx-4 mt-3 flex items-center justify-between gap-2 text-xs text-[#0C6B41] bg-[#EDF7F2] border border-[#CBEAD9] px-3 py-2 rounded-md">
                <span>
                  {draftTeach?.targetExcelHeader ? (
                    <strong className="text-[#065F46] mr-1">
                      Teaching Excel Field: {draftTeach.targetExcelHeader} ({draftTeach.targetCellRef || draftTeach.targetFieldKey}) —{" "}
                    </strong>
                  ) : null}
                  {guidedTeachStep === "pick-label"
                    ? leftTab === "pairs"
                      ? "Step 1: Click any Form Pair to capture its label and value"
                      : leftTab === "preview"
                      ? "Step 1: Click or draw a box around the label on the PDF"
                      : "Step 1: Click the Label line in the PDF"
                    : `Step 2: Now click or draw the Value for "${draftTeach?.sourceLabel}"`}
                </span>
                <button
                  type="button"
                  onClick={() => {
                    setGuidedTeachStep("idle");
                    setDraftTeach(null);
                  }}
                  title="Cancel guided 2-step teaching mode without saving a rule."
                  className="font-semibold hover:underline shrink-0"
                >
                  Cancel
                </button>
              </div>
            )}

            {leftTab === "preview" ? (
              <div className="flex-1 min-h-0 flex flex-col overflow-hidden">
                <div className="px-4 py-2 border-b border-[#ECEFF4] bg-[#FAFBFD] flex flex-wrap items-center justify-between gap-2 text-[11px]">
                  <div className="flex items-center gap-1">
                    <span className="text-[#64748B] mr-1">Zoom:</span>
                    {(["fit", 100, 125, 150] as const).map((z) => (
                      <button
                        key={String(z)}
                        type="button"
                        onClick={() => setPdfZoom(z)}
                        title={
                          z === "fit"
                            ? "Scale the PDF page automatically to fit the preview panel width."
                            : `Set the PDF page preview zoom to ${z}%.`
                        }
                        className={`px-2 py-0.5 rounded font-mono tabular-nums transition-colors ${
                          pdfZoom === z
                            ? "bg-white text-[#0F172A] border border-[#CBD5E1] font-semibold"
                            : "text-[#475569] hover:text-[#0F172A]"
                        }`}
                      >
                        {z === "fit" ? "Fit" : `${z}%`}
                      </button>
                    ))}
                  </div>
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => {
                        setBoxSelectMode((prev) => !prev);
                        setDragBoxStart(null);
                        setDragBoxCurr(null);
                        setCapturedBox(null);
                      }}
                      title="Draw a rectangle directly anywhere on the PDF page to read text (with offline OCR fallback)"
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-semibold rounded border transition-colors whitespace-nowrap ${
                        boxSelectMode
                          ? "bg-[#0C6B41] text-white border-[#0C6B41] shadow-sm"
                          : "bg-[#EDF7F2] text-[#065F46] border-[#6EE7B7] hover:bg-[#D1FAE5]"
                      }`}
                    >
                      <Crop className="w-3.5 h-3.5" aria-hidden="true" />
                      {boxSelectMode ? "Drawing box..." : "Draw Box on PDF"}
                    </button>
                    {highlightField && (
                      <button
                        type="button"
                        onClick={() => setHighlightField(null)}
                        title="Hide the active highlight box from the PDF page"
                        className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border border-[#CBD5E1] bg-white text-[#475569] hover:text-[#0F172A] hover:bg-[#F8FAFC] whitespace-nowrap cursor-pointer"
                      >
                        <EyeOff className="w-3 h-3" aria-hidden="true" />
                        Hide box
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={() => {
                        if (pdfZoom === "fit") setPdfZoom(100);
                        else if (pdfZoom === 150) setPdfZoom(125);
                        else if (pdfZoom === 125) setPdfZoom(100);
                        else setPdfZoom("fit");
                      }}
                      title="Zoom out"
                      aria-label="Zoom out PDF"
                      className="p-1 text-[#475569] border border-[#E2E8F0] rounded bg-white hover:bg-[#F8FAFC]"
                    >
                      <ZoomOut className="w-3 h-3" />
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        if (pdfZoom === "fit") setPdfZoom(125);
                        else if (pdfZoom === 100) setPdfZoom(125);
                        else if (pdfZoom === 125) setPdfZoom(150);
                      }}
                      disabled={pdfZoom === 150}
                      title="Zoom in"
                      aria-label="Zoom in PDF"
                      className="p-1 text-[#475569] border border-[#E2E8F0] rounded bg-white hover:bg-[#F8FAFC] disabled:opacity-40"
                    >
                      <ZoomIn className="w-3 h-3" />
                    </button>
                  </div>
                </div>

                {boxSelectMode && !capturedBox && (
                  <div className="px-4 py-1.5 bg-[#EDF7F2] border-b border-[#CBEAD9] text-[11px] text-[#14532D] flex items-center justify-between gap-2">
                    <span>Click and drag a box anywhere on this PDF page to capture missing text.</span>
                    <button
                      type="button"
                      onClick={() => setBoxSelectMode(false)}
                      title="Exit Draw Box mode and return to normal page browsing."
                      className="font-semibold hover:underline shrink-0"
                    >
                      Done
                    </button>
                  </div>
                )}

                {boxLayoutProfiles.length > 0 && currentPdf && (
                  <div className="px-4 py-1.5 bg-[#F8FAFC] border-b border-[#ECEFF4] flex flex-wrap items-center gap-x-2 gap-y-1 text-[10px] text-[#475569]">
                    <span className="font-medium text-[#0F172A]">Saved box profiles:</span>
                    {boxLayoutProfiles
                      .filter((p) => p.pageCount === currentPdf.pageCount)
                      .slice(0, 3)
                      .map((p) => (
                        <span
                          key={p.id}
                          className="inline-flex items-center gap-1 px-1.5 py-0.5 bg-white border border-[#E2E8F0] rounded"
                        >
                          <span>
                            {p.name} ({p.boxes.length})
                          </span>
                          {onDeleteBoxLayoutProfile && (
                            <button
                              type="button"
                              onClick={() => onDeleteBoxLayoutProfile(p.id)}
                              title={`Remove box profile "${p.name}"`}
                              className="text-[#94A3B8] hover:text-[#DC2626]"
                            >
                              <X className="w-2.5 h-2.5" aria-hidden="true" />
                            </button>
                          )}
                        </span>
                      ))}
                  </div>
                )}

                {capturedBox && (
                  <div className="px-4 py-2.5 bg-[#F0F9F4] border-b border-[#CBEAD9] space-y-2 text-xs">
                    <div className="flex flex-wrap items-center gap-2">
                      <span className="font-semibold text-[#14532D] shrink-0">
                        {isBoxOcrReading
                          ? "Reading box (OCR)..."
                          : capturedBox.ocrUsed
                          ? "OCR Captured:"
                          : "Captured:"}
                      </span>
                      <input
                        type="text"
                        dir="auto"
                        value={capturedBox.text}
                        onChange={(e) => setCapturedBox({ ...capturedBox, text: e.target.value })}
                        placeholder={
                          isBoxOcrReading
                            ? "Running offline OCR on selected box..."
                            : "No text found — type value manually"
                        }
                        className="flex-1 min-w-[140px] px-2 py-1 text-xs font-mono bg-white border border-[#CBD5E1] rounded"
                      />
                    </div>
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <select
                        value={capturedBox.targetKey}
                        onChange={(e) => setCapturedBox({ ...capturedBox, targetKey: e.target.value })}
                        aria-label="Assign captured box to field"
                        className="flex-1 min-w-[140px] px-2 py-1 text-xs bg-white border border-[#CBD5E1] rounded"
                      >
                        {activeTemplate.fields.map((f) => (
                          <option key={f.key} value={f.key}>
                            {f.label}
                          </option>
                        ))}
                      </select>
                      <div className="flex items-center gap-1.5 shrink-0">
                        <button
                          type="button"
                          onClick={() => setCapturedBox(null)}
                          title="Discard this captured box text without updating any field."
                          className="px-2 py-1 text-[11px] text-[#475569] hover:text-[#0F172A]"
                        >
                          Cancel
                        </button>
                        <button
                          type="button"
                          onClick={() => handleApplyCapturedBox(false)}
                          title="Copy the captured box text into the selected field for this PDF only."
                          className="px-2.5 py-1 text-[11px] font-medium bg-white border border-[#CBD5E1] text-[#0F172A] rounded hover:bg-[#F8FAFC]"
                        >
                          Apply
                        </button>
                        <button
                          type="button"
                          onClick={() => handleApplyCapturedBox(true)}
                          title="Copy this text into the selected field AND remember this box position so similar PDFs auto-fill next time."
                          className="px-2.5 py-1 text-[11px] font-medium bg-[#0C6B41] text-white rounded hover:bg-[#095534]"
                        >
                          Apply &amp; Learn
                        </button>
                      </div>
                    </div>
                  </div>
                )}

                <div
                  ref={previewScrollRef}
                  className="flex-1 min-h-0 overflow-scroll bg-[#F1F5F9] p-4 sb-pdf-scroll"
                >
                  {renderError ? (
                    <div className="p-6 text-xs text-[#64748B] text-center">{renderError}</div>
                  ) : (
                    <div className="min-w-full w-fit flex justify-center">
                    <div
                      ref={pageWrapRef}
                      onMouseDown={handleBoxPointerDown}
                      onMouseMove={handleBoxPointerMove}
                      onMouseUp={handleBoxPointerUp}
                      onMouseLeave={() => {
                        if (dragBoxStart) handleBoxPointerUp();
                      }}
                      className={`relative inline-block select-none ${
                        boxSelectMode ? "cursor-crosshair" : ""
                      }`}
                    >
                      <canvas
                        ref={canvasRef}
                        className={`bg-white shadow-sm border border-[#E2E8F0] h-auto block transition-opacity duration-150 ${
                          pdfZoom === "fit" ? "max-w-full" : ""
                        } ${isRenderingPage ? "opacity-45" : "opacity-100"}`}
                      />
                      {boxSelectMode && dragBoxStart && dragBoxCurr && (
                        <div
                          className="pointer-events-none absolute border-2 border-dashed border-[#0C6B41] bg-[#0C6B41]/15 z-20"
                          style={{
                            left: `${Math.min(dragBoxStart.x, dragBoxCurr.x) * 100}%`,
                            top: `${Math.min(dragBoxStart.y, dragBoxCurr.y) * 100}%`,
                            width: `${Math.abs(dragBoxCurr.x - dragBoxStart.x) * 100}%`,
                            height: `${Math.abs(dragBoxCurr.y - dragBoxStart.y) * 100}%`,
                          }}
                        />
                      )}
                      {capturedBox && capturedBox.page === pageNumber && (
                        <div
                          className="pointer-events-none absolute border-2 border-[#0C6B41] bg-[#0C6B41]/20 z-20"
                          style={{
                            left: `${capturedBox.normX * 100}%`,
                            top: `${capturedBox.normY * 100}%`,
                            width: `${capturedBox.normW * 100}%`,
                            height: `${capturedBox.normH * 100}%`,
                          }}
                        />
                      )}
                      {isRenderingPage && (
                        <div className="pointer-events-none absolute inset-0 flex items-center justify-center">
                          <span className="inline-flex items-center gap-2 px-3 py-1.5 text-xs font-medium text-[#0F172A] bg-white/95 border border-[#E2E8F0] rounded-md shadow-sm tabular-nums">
                            <Loader2 className="w-3.5 h-3.5 text-[#0C6B41] animate-spin" aria-hidden="true" />
                            Rendering page {pageNumber}...
                          </span>
                        </div>
                      )}

                      {/* Detected field bounding-box overlays on the current page */}
                      {!isRenderingPage &&
                        !boxSelectMode &&
                        currentPdf.pairs
                          .filter(
                            (p) =>
                              p.page === pageNumber &&
                              typeof p.normX === "number" &&
                              typeof p.normY === "number"
                          )
                          .map((pair) => {
                            const leftPct = Math.max(0, Math.min(92, pair.normX * 100));
                            const topPct = Math.max(0, Math.min(96, (pair.normY - 0.01) * 100));
                            const widthPct = Math.max(
                              8,
                              Math.min(98 - leftPct, (pair.normW ?? 0.24) * 100)
                            );
                            const heightPct = Math.max(
                              2.2,
                              Math.min(18, (pair.normH ?? 0.025) * 100)
                            );

                            return (
                              <button
                                key={`overlay-${pair.id}`}
                                type="button"
                                onClick={() => handlePairClick(pair)}
                                title={`${pair.label}: ${pair.value || "(blank)"}`}
                                className={`absolute rounded-sm transition-colors ${
                                  isAnyPickMode
                                    ? "border border-[#0C6B41]/55 bg-[#0C6B41]/10 hover:bg-[#0C6B41]/25 cursor-crosshair"
                                    : "border border-transparent hover:border-[#0C6B41]/40 hover:bg-[#0C6B41]/8 cursor-default"
                                }`}
                                style={{
                                  left: `${leftPct.toFixed(2)}%`,
                                  top: `${topPct.toFixed(2)}%`,
                                  width: `${widthPct.toFixed(2)}%`,
                                  height: `${heightPct.toFixed(2)}%`,
                                }}
                              />
                            );
                          })}

                      {/* Active focused / inspected field tight highlight spotlight */}
                      {highlightField &&
                        highlightField.page === pageNumber &&
                        typeof highlightField.normY === "number" &&
                        (() => {
                          const hasX = typeof highlightField.normX === "number";
                          const leftPct = hasX
                            ? Math.max(1, Math.min(86, highlightField.normX! * 100 - 0.5))
                            : 3;
                          const widthPct = hasX
                            ? Math.max(
                                12,
                                Math.min(96 - leftPct, (highlightField.normW ?? 0.34) * 100 + 2)
                              )
                            : 94;
                          const topPct = Math.max(
                            0.5,
                            Math.min(95, highlightField.normY * 100 - 1.2)
                          );
                          const heightPct = Math.max(
                            2.8,
                            Math.min(20, (highlightField.normH ?? 0.028) * 100 + 0.6)
                          );
                          return (
                            <div
                              ref={highlightBoxRef}
                              className="pointer-events-none absolute rounded-sm border-2 border-[#0C6B41] bg-[#0C6B41]/15 z-10"
                              style={{
                                left: `${leftPct.toFixed(2)}%`,
                                width: `${widthPct.toFixed(2)}%`,
                                top: `${topPct.toFixed(2)}%`,
                                height: `${heightPct.toFixed(2)}%`,
                              }}
                            >
                              <span className="pointer-events-auto absolute -top-5 left-0 inline-flex items-center gap-1 px-1.5 py-0.5 text-[10px] font-semibold bg-[#0C6B41] text-white rounded whitespace-nowrap shadow-sm tabular-nums">
                                <span>
                                  {highlightField.label}
                                  {typeof highlightField.ocrConfidence === "number"
                                    ? ` · ${highlightField.ocrConfidence}% OCR`
                                    : ""}
                                </span>
                                <button
                                  type="button"
                                  onClick={(e) => {
                                    e.stopPropagation();
                                    setHighlightField(null);
                                  }}
                                  title="Hide highlight box"
                                  aria-label="Hide highlight box"
                                  className="hover:bg-white/20 rounded p-0.5 -mr-0.5 cursor-pointer"
                                >
                                  <X className="w-2.5 h-2.5" aria-hidden="true" />
                                </button>
                              </span>
                            </div>
                          );
                        })()}
                    </div>
                    </div>
                  )}
                </div>
                {currentPdf.pageCount > 1 && (
                  <div className="px-4 py-2 border-t border-[#ECEFF4] flex items-center justify-between text-xs text-[#475569]">
                    <button
                      type="button"
                      onClick={() => setPageNumber((p) => Math.max(1, p - 1))}
                      disabled={pageNumber <= 1}
                      title="Go to the previous page of this PDF."
                      className="inline-flex items-center gap-1 px-2 py-1 border border-[#CBD5E1] rounded hover:bg-[#F8FAFC] disabled:opacity-40"
                    >
                      <ChevronLeft className="w-3.5 h-3.5" />
                      Prev
                    </button>
                    <span className="font-mono tabular-nums">
                      {pageNumber} / {currentPdf.pageCount}
                    </span>
                    <button
                      type="button"
                      onClick={() =>
                        setPageNumber((p) => Math.min(currentPdf.pageCount, p + 1))
                      }
                      disabled={pageNumber >= currentPdf.pageCount}
                      title="Go to the next page of this PDF."
                      className="inline-flex items-center gap-1 px-2 py-1 border border-[#CBD5E1] rounded hover:bg-[#F8FAFC] disabled:opacity-40"
                    >
                      Next
                      <ChevronRight className="w-3.5 h-3.5" />
                    </button>
                  </div>
                )}
              </div>
            ) : (
              <div className="flex-1 min-h-0 flex flex-col min-w-0 overflow-hidden">
                <div className="px-4 py-2.5 border-b border-[#ECEFF4] flex flex-wrap items-center gap-2">
                  <div className="relative flex-1 min-w-[140px]">
                    <Search className="w-3.5 h-3.5 text-[#64748B] absolute left-2.5 top-1/2 -translate-y-1/2" aria-hidden="true" />
                    <input
                      ref={textFilterRef}
                      type="text"
                      dir="auto"
                      value={textFilter}
                      onChange={(e) => setTextFilter(e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === "Escape" && textFilter) {
                          e.preventDefault();
                          setTextFilter("");
                        }
                      }}
                      placeholder={leftTab === "pairs" ? "Filter labels or values... (Ctrl+F)" : "Filter lines... (Ctrl+F)"}
                      className="w-full pl-8 pr-7 py-1.5 text-xs bg-[#F8FAFC] border border-[#CBD5E1] rounded-md focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/30"
                    />
                    {textFilter && (
                      <button
                        type="button"
                        onClick={() => setTextFilter("")}
                        aria-label="Clear filter"
                        title="Clear search filter"
                        className="absolute right-2 top-1/2 -translate-y-1/2 text-[#64748B] hover:text-[#0F172A] p-0.5 rounded"
                      >
                        <X className="w-3 h-3" aria-hidden="true" />
                      </button>
                    )}
                  </div>
                  {leftTab === "text" && currentPdf.hasSideBySideColumns && (
                    <div className="flex items-center gap-0.5 p-0.5 bg-[#F1F5F9] rounded-md shrink-0">
                      {(["all", "left", "right"] as const).map((side) => (
                        <button
                          key={side}
                          type="button"
                          onClick={() => setColumnFilter(side)}
                          title={
                            side === "all"
                              ? "Show extracted text lines from both columns."
                              : side === "left"
                              ? "Show only text lines from the left column."
                              : "Show only text lines from the right column."
                          }
                          className={`px-2 py-1 text-[11px] font-medium rounded ${
                            columnFilter === side ? "bg-white text-[#0F172A] shadow-sm" : "text-[#475569]"
                          }`}
                        >
                          {side === "all" ? "All" : side === "left" ? "L" : "R"}
                        </button>
                      ))}
                    </div>
                  )}
                </div>

                <div className="flex-1 overflow-auto divide-y divide-[#F1F5F9]">
                  {leftTab === "pairs" ? (
                    filteredPairs.length === 0 ? (
                      <p className="p-6 text-xs text-[#64748B] text-center">
                        No structured key-value pairs found. Switch to Lines or Page view.
                      </p>
                    ) : (
                      filteredPairs.map((pair) => (
                        <button
                          key={pair.id}
                          type="button"
                          onClick={() => handlePairClick(pair)}
                          title={
                            isAnyPickMode
                              ? `Click to assign "${pair.value || "(empty)"}" to the field you are teaching.`
                              : `Detected PDF pair — use Teach or the crosshair icon on a field to map "${pair.label}".`
                          }
                          className={`w-full text-left px-4 py-2 transition-colors ${
                            isAnyPickMode
                              ? "hover:bg-[#EDF7F2] cursor-crosshair"
                              : "hover:bg-[#F8FAFC] cursor-default"
                          }`}
                        >
                          <div className="flex items-baseline justify-between gap-2">
                            <span className="text-[11px] font-medium text-[#475569] truncate">
                              {pair.label}
                              {pair.occurrence > 1 ? ` #${pair.occurrence}` : ""}
                            </span>
                            <span className="text-[10px] text-[#94A3B8] shrink-0">
                              p.{pair.page}
                            </span>
                          </div>
                          <p
                            dir="auto"
                            className={`text-xs font-mono mt-0.5 break-words ${
                              pair.value ? "text-[#0F172A]" : "text-[#94A3B8] italic"
                            }`}
                          >
                            {pair.value || "(empty cell)"}
                          </p>
                        </button>
                      ))
                    )
                  ) : filteredLines.length === 0 ? (
                    <p className="p-6 text-xs text-[#64748B] text-center">No matching lines.</p>
                  ) : (
                    filteredLines.map((line, i) => (
                      <button
                        key={line.id}
                        type="button"
                        onClick={() => handleLineClick(line.text, line.page)}
                        title={
                          isAnyPickMode
                            ? "Click this PDF line to capture it for the teaching step."
                            : "Raw PDF text line — use Teach or a field crosshair icon to pick it."
                        }
                        className={`w-full text-left px-4 py-2 flex items-start gap-2.5 text-xs transition-colors ${
                          isAnyPickMode
                            ? "hover:bg-[#EDF7F2] cursor-crosshair"
                            : "hover:bg-[#F8FAFC] cursor-default"
                        }`}
                      >
                        <span className="text-[#94A3B8] font-mono w-9 shrink-0 tabular-nums">
                          {line.page}:{i + 1}
                        </span>
                        <span dir="auto" className="text-[#1E293B] break-words min-w-0 flex-1 font-mono">
                          {line.text}
                        </span>
                      </button>
                    ))
                  )}
                </div>
              </div>
            )}
          </div>
          )}

          {!(leftCollapsed && isSplitDesktop) && (
            <VerticalSplitHandle
              containerRef={splitContainerRef}
              locked={splitLayout.locked}
              onResizePct={setSplitLeftPct}
              minPct={20}
              maxPct={68}
            />
          )}

          {/* Right Panel: Clean Extracted Fields with Inline Teach & Remember */}
          <div className="flex-1 sb-surface flex flex-col min-w-0 min-h-0 overflow-hidden">
            <div className="border-b border-[#EBF0F5] shrink-0">
              {/* Row 1: Title, counts, batch stepper, and view filter tabs */}
              <div className="px-4 py-3 flex flex-wrap items-center justify-between gap-2.5">
                <div className="flex items-center gap-3 min-w-0">
                  <div>
                    <h3 className="text-sm font-semibold text-[#0F172A]">
                      Extracted fields
                    </h3>
                    <p className="text-xs text-[#64748B] tabular-nums">
                      {matchedCount} of {totalFieldCount} filled
                      <span className="mx-1.5" aria-hidden="true">·</span>
                      <span className="text-[#0C6B41] font-medium">
                        {selectedFieldKeys.size} selected
                      </span>
                    </p>
                  </div>
                  {batchPosition && batchPosition.total > 1 && onStepBatch && (
                    <div className="inline-flex items-center gap-1 px-1.5 py-0.5 bg-[#F1F5F9] border border-[#E2E8F0] rounded-lg text-[11px] font-mono text-[#334155] shrink-0">
                      <button
                        type="button"
                        onClick={() => onStepBatch(-1)}
                        disabled={batchPosition.index <= 0}
                        title="Previous queued PDF (Alt+←)"
                        aria-label="Previous queued PDF"
                        className="p-0.5 rounded hover:bg-white disabled:opacity-35 cursor-pointer"
                      >
                        <ChevronLeft className="w-3.5 h-3.5" />
                      </button>
                      <span className="px-1 tabular-nums">
                        {batchPosition.index + 1}/{batchPosition.total}
                      </span>
                      <button
                        type="button"
                        onClick={() => onStepBatch(1)}
                        disabled={batchPosition.index >= batchPosition.total - 1}
                        title="Next queued PDF (Alt+→)"
                        aria-label="Next queued PDF"
                        className="p-0.5 rounded hover:bg-white disabled:opacity-35 cursor-pointer"
                      >
                        <ChevronRight className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  )}
                </div>

                <div className="flex flex-wrap items-center gap-2 shrink-0">
                  <LayoutLockControls
                    locked={splitLayout.locked}
                    onToggleLock={toggleSplitLock}
                    onReset={resetSplitLayout}
                    leftPct={splitLayout.leftPct}
                    panelHeight={splitLayout.panelHeight}
                    leftCollapsed={leftCollapsed}
                    onToggleLeftCollapsed={() => setLeftCollapsed((v) => !v)}
                    collapseLabel="PDF panel"
                  />
                  <div className="sb-seg shrink-0">
                  {((activeWorkbook
                    ? ["excel", "all", "core", "filled", "blank", "issues"]
                    : ["all", "core", "filled", "blank", "issues"]) as ("excel" | "all" | "core" | "filled" | "blank" | "issues")[]
                  ).map((mode) => (
                    <button
                      key={mode}
                      type="button"
                      data-active={fieldFilter === mode ? "true" : "false"}
                      onClick={() => setFieldFilter(mode)}
                      title={
                        mode === "excel"
                          ? "Prioritize labels from your active Excel Data sheet side-by-side with current Excel cell values."
                          : mode === "all"
                          ? "Show every field from the active template."
                          : mode === "core"
                          ? "Show only essential customer identity, account, and contact fields."
                          : mode === "filled"
                          ? "Show only fields that currently have a value."
                          : mode === "blank"
                          ? "Show only empty fields so you can quickly verify or fill missing details."
                          : "Show only fields flagged with format warnings or possible mix-ups."
                      }
                      className={`sb-seg-btn ${
                        fieldFilter !== mode && mode === "issues" && issueFieldKeys.size > 0
                          ? "!text-[#B42318]"
                          : ""
                      }`}
                    >
                      {mode === "excel"
                        ? "Excel Data Sheet"
                        : mode === "all"
                        ? "All"
                        : mode === "core"
                        ? "Core"
                        : mode === "filled"
                        ? "Filled"
                        : mode === "blank"
                        ? "Blank"
                        : `Issues${issueFieldKeys.size > 0 ? ` (${issueFieldKeys.size})` : ""}`}
                    </button>
                  ))}
                  </div>
                </div>
              </div>

              {/* Row 2: Grouped Smart Tools & Teaching Action Bar */}
              <div className="px-4 py-2 border-t border-[#F0F4F8] bg-[#FAFBFD] flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-2">
                  <div className="sb-btn-group">
                    <button
                      type="button"
                      onClick={onAiReadForm}
                      disabled={isAiReading || (!currentPdf.hasTextLayer && currentPdf.lines.length === 0)}
                      title="Re-run offline semantic matcher & Excel column alignment (zero internet required)"
                      data-accent="true"
                    >
                      <Sparkles className="w-3.5 h-3.5" aria-hidden="true" />
                      <span>{isAiReading ? "Reading..." : "AI Re-Read"}</span>
                    </button>
                    {onAiFixLabelsFromForms && activeWorkbook && (
                      <button
                        type="button"
                        onClick={onAiFixLabelsFromForms}
                        disabled={isAiReading}
                        title="Use linked Form sheets & section context to automatically fix rough or mis-mapped Excel Data sheet labels (100% offline)"
                      >
                        <Wand2 className="w-3.5 h-3.5 text-[#0369A1]" aria-hidden="true" />
                        <span>AI Fix Labels</span>
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={onDeepRescueFields}
                      disabled={!currentPdf.hasTextLayer && currentPdf.lines.length === 0}
                      title="Scan unmatched PDF boxes & gazetteer values for missing fields and show clickable preview suggestions"
                    >
                      <Search className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                      <span>Deep Rescue</span>
                    </button>
                    {onSplitAddressFields && (
                      <button
                        type="button"
                        onClick={onSplitAddressFields}
                        title="AI Mini Mind: Split single-line Current Address into Line 1 (street/locality) and Line 2 (Tehsil / District)"
                      >
                        <Scissors className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                        <span>Split Addr L1/L2</span>
                      </button>
                    )}
                    {onSplitBranchFields && (
                      <button
                        type="button"
                        onClick={onSplitBranchFields}
                        title="AI Mini Mind: Separate combined branch string (e.g. 1894 CHOWK AZAM) into Branch Code and Branch Name"
                      >
                        <Scissors className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                        <span>Split Branch</span>
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={onNormalizeFields}
                      title="Format CNIC dashes, uppercase IBAN & Latin names/addresses, standardize DD-MM-YYYY dates, normalize +92 mobile to 03..., and clean Urdu OCR spacing/punctuation"
                    >
                      <Wand2 className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                      <span>Clean</span>
                    </button>
                  </div>

                  <button
                    type="button"
                    onClick={handleStartGuidedTeach}
                    title={
                      guidedTeachStep !== "idle"
                        ? "Cancel guided Label → Value teaching mode."
                        : "Start 2-step teaching: click a PDF label, then click its value to teach offline memory permanently."
                    }
                    className={
                      guidedTeachStep !== "idle"
                        ? "sb-btn-primary sb-btn-compact"
                        : "sb-btn-soft sb-btn-compact"
                    }
                  >
                    <MousePointerClick className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>{guidedTeachStep !== "idle" ? "Cancel Teach" : "Teach Label → Value"}</span>
                  </button>
                </div>

                <div className="flex flex-wrap items-center gap-2 text-[11px] text-[#64748B]">
                  <button
                    type="button"
                    onClick={handleCopySummary}
                    disabled={selectedFieldKeys.size === 0}
                    title="Copy selected fields as a clean text summary"
                    className="sb-btn-secondary sb-btn-compact !h-[1.75rem] !px-2 !text-[11px]"
                  >
                    {copiedSummary ? (
                      <>
                        <Check className="w-3 h-3 text-[#0C6B41]" aria-hidden="true" />
                        <span>Copied</span>
                      </>
                    ) : (
                      <>
                        <Copy className="w-3 h-3" aria-hidden="true" />
                        <span>Copy</span>
                      </>
                    )}
                  </button>
                  <span className="inline-flex items-center gap-1.5">
                    <span className="sb-toolbar-label">Role</span>
                    <select
                      value={applicantRole}
                      onChange={(e) => onChangeApplicantRole(e.target.value as ApplicantRole)}
                      aria-label="Applicant Role"
                      className="sb-select !h-[1.75rem] !text-[11px] !px-2"
                    >
                      <option value="Primary Applicant">Primary Applicant</option>
                      <option value="Joint Applicant 2">Joint Applicant 2</option>
                      <option value="Joint Applicant 3">Joint Applicant 3</option>
                      <option value="Authorized Signatory">Authorized Signatory</option>
                    </select>
                  </span>
                </div>
              </div>

              {/* Row 3: Quick Field Selection Strip */}
              <div className="px-4 py-1.5 border-t border-[#F0F4F8] bg-white flex flex-wrap items-center gap-x-2.5 gap-y-1 text-[11px] text-[#64748B]">
                <span className="sb-toolbar-label">Select</span>
                {excelOrderedFields.length > 0 && (
                  <>
                    <button
                      type="button"
                      onClick={() => handleQuickSelect("changes")}
                      title="Check only Excel labels where PDF has a new or different non-blank value (old Excel data in checked cells will be replaced)"
                      className="text-[#B45309] font-semibold hover:underline cursor-pointer"
                    >
                      Changes only
                    </button>
                    <span aria-hidden="true">·</span>
                    <button
                      type="button"
                      onClick={() => handleQuickSelect("blanks")}
                      title="Check only Excel labels that are currently empty so existing Excel values stay untouched"
                      className="text-[#0C6B41] font-semibold hover:underline cursor-pointer"
                    >
                      Fill blanks
                    </button>
                    <span aria-hidden="true">·</span>
                  </>
                )}
                {excelMappedKeys && excelMappedKeys.size > 0 && (
                  <>
                    <button
                      type="button"
                      onClick={() => handleQuickSelect("excel")}
                      title="Select all fields matched with the active Excel Data sheet for this account type"
                      className="text-[#0C6B41] font-semibold hover:underline cursor-pointer"
                    >
                      Excel matched
                    </button>
                    <span aria-hidden="true">·</span>
                  </>
                )}
                <button
                  type="button"
                  onClick={() => handleQuickSelect("core")}
                  title="Check only the core essential fields for saving to Excel."
                  className="text-[#0C6B41] font-medium hover:underline cursor-pointer"
                >
                  Core
                </button>
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={() => handleQuickSelect("filled")}
                  title="Check every field that currently has an extracted value."
                  className="text-[#334155] font-medium hover:underline cursor-pointer"
                >
                  Filled
                </button>
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={() => handleQuickSelect("all")}
                  title="Check every single field in the template including blank ones."
                  className="text-[#334155] font-medium hover:underline cursor-pointer"
                >
                  All
                </button>
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={() => handleQuickSelect("none")}
                  title="Uncheck all fields so you can manually choose only specific fields to update."
                  className="text-[#64748B] hover:text-[#0F172A] hover:underline cursor-pointer"
                >
                  None
                </button>
                {onToggleAutoSelectExcelOnly && excelMappedKeys && excelMappedKeys.size > 0 && (
                  <>
                    <span className="sb-divider !h-3.5 mx-0.5" aria-hidden="true" />
                    <label
                      className="inline-flex items-center gap-1.5 text-[#0F172A] cursor-pointer select-none"
                      title="Automatically check only fields matching your active Excel Data sheet and account type"
                    >
                      <input
                        type="checkbox"
                        checked={autoSelectExcelOnly}
                        onChange={(e) => onToggleAutoSelectExcelOnly(e.target.checked)}
                        className="w-3 h-3 accent-[#0C6B41]"
                      />
                      <span>Auto-select Excel matches</span>
                    </label>
                  </>
                )}
              </div>
            </div>

            {/* Guided 2-Step Teach Confirmation Card */}
            {guidedTeachStep === "confirm" && draftTeach && (
              <div className="mx-4 mt-3 p-3.5 bg-[#F0F9F4] border border-[#CBEAD9] rounded-md space-y-2.5">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-xs font-semibold text-[#14532D]">
                    Teach mapping (offline memory)
                  </span>
                  <button
                    type="button"
                    onClick={() => {
                      setDraftTeach(null);
                      setGuidedTeachStep("idle");
                    }}
                    title="Cancel without saving this label mapping."
                    className="text-[11px] text-[#475569] hover:text-[#0F172A]"
                  >
                    Cancel
                  </button>
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-2 text-xs">
                  <div className="bg-white border border-[#D1FAE5] rounded px-2.5 py-1.5 min-w-0">
                    <span className="text-[10px] text-[#64748B] block">PDF Label</span>
                    <span className="font-medium text-[#0F172A] truncate block">
                      {draftTeach.sourceLabel}
                    </span>
                  </div>
                  <div className="bg-white border border-[#D1FAE5] rounded px-2.5 py-1.5 min-w-0">
                    <span className="text-[10px] text-[#64748B] block">Value</span>
                    <input
                      type="text"
                      dir="auto"
                      value={draftTeach.value}
                      onChange={(e) =>
                        setDraftTeach({ ...draftTeach, value: e.target.value })
                      }
                      className="w-full font-mono text-[#0F172A] bg-transparent focus:outline-none"
                    />
                  </div>
                  <div className="bg-white border border-[#D1FAE5] rounded px-2.5 py-1.5 min-w-0">
                    <span className="text-[10px] text-[#64748B] block">Save to field</span>
                    {draftTeach.targetExcelHeader ? (
                      <span className="font-semibold text-[#0C6B41] block truncate text-xs mt-0.5" title={`${draftTeach.targetExcelHeader} (${draftTeach.targetCellRef || draftTeach.targetFieldKey})`}>
                        {draftTeach.targetExcelHeader} ({draftTeach.targetCellRef || draftTeach.targetFieldKey})
                      </span>
                    ) : (
                      <select
                        value={draftTeach.targetFieldKey}
                        onChange={(e) =>
                          setDraftTeach({ ...draftTeach, targetFieldKey: e.target.value })
                        }
                        className="w-full text-xs font-medium text-[#0F172A] bg-transparent focus:outline-none"
                      >
                        {activeTemplate.fields.map((f) => (
                          <option key={f.key} value={f.key}>
                            {f.label}
                          </option>
                        ))}
                      </select>
                    )}
                  </div>
                </div>
                <div className="flex justify-end">
                  <button
                    type="button"
                    onClick={handleConfirmDraftTeach}
                    title="Apply this value to the selected field and permanently remember this PDF label mapping in offline memory."
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-[#0C6B41] rounded-md hover:bg-[#095534]"
                  >
                    <BookmarkCheck className="w-3.5 h-3.5" aria-hidden="true" />
                    Save &amp; Remember
                  </button>
                </div>
              </div>
            )}

            {/* AI Second-Opinion Audit Findings Panel */}
            {aiAuditResult && (
              <OfflineAiCheckPanel
                aiAuditResult={aiAuditResult}
                activeTemplate={activeTemplate}
                onApplyAllAiSuggestions={onApplyAllAiSuggestions}
                onApplyAiSuggestion={onApplyAiSuggestion}
                onDismissAiAudit={onDismissAiAudit}
              />
            )}

            <div className="flex-1 min-h-[240px] overflow-auto">
              {fieldFilter === "excel" && excelComparisonRows.length > 0 ? (
                <>
                  {/* Compact Account-Type Control Bar (Flat Excel Sequence, No Grouping) */}
                  <div className="px-3 py-2 bg-[#F8FAFC] border-b border-[#CBD5E1] flex flex-wrap items-center justify-between gap-2 text-[11px]">
                    <div className="flex flex-wrap items-center gap-2 text-[#334155]">
                      <span className="font-semibold text-[#0F172A]">Account Type:</span>
                      <span className="font-semibold text-[#0C6B41]">
                        {ACCOUNT_PACKET_LABELS[packetType]}
                      </span>
                      <span className="text-[#64748B]">
                        · Exact Excel Data sheet order ({excelComparisonRows.length} rows) · Extra PDF fields kept separate below
                      </span>
                    </div>
                    <button
                      type="button"
                      onClick={handleAutoSelectByAccountType}
                      title="Check only required fields for this account type whose values need updating, and uncheck matching or non-required fields"
                      className="px-2.5 py-1 rounded-md border border-[#CBE7D8] bg-[#EFF7F3] hover:bg-[#E1F3EA] text-[#0C6B41] font-semibold cursor-pointer transition-colors"
                    >
                      Auto-select for {ACCOUNT_PACKET_LABELS[packetType]}
                    </button>
                  </div>
                  {/* 4-Column Side-by-Side Comparison Table: EXCEL (Labels | Values) | PDF (Labels | Values) */}
                  <div className="overflow-x-auto">
                    <table className="w-full min-w-[720px] border-collapse table-fixed">
                      <thead className="sticky top-0 z-10">
                        <tr className="text-[11px] font-bold uppercase tracking-wider">
                          <th
                            colSpan={2}
                            className="px-3 py-2 text-left bg-[#EFF7F3] text-[#0C6B41] border-b border-r-2 border-[#CBD5E1]"
                          >
                            <span className="inline-flex items-center gap-1.5">
                              <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
                              Excel
                              <span className="font-medium normal-case tracking-normal text-[#475569]">
                                · {activeWorkbook?.masterSheetName || "Data Sheet"}
                              </span>
                            </span>
                          </th>
                          <th
                            colSpan={2}
                            className="px-3 py-2 text-left bg-[#F4F6F9] text-[#0F172A] border-b border-[#CBD5E1]"
                          >
                            <span className="inline-flex items-center gap-1.5">
                              <FileText className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                              PDF
                              <span className="font-medium normal-case tracking-normal text-[#64748B]">
                                · Extracted Data
                              </span>
                            </span>
                          </th>
                        </tr>
                        <tr className="text-[11px] font-semibold text-[#475569] bg-[#FAFBFD]">
                          <th className="px-2.5 py-1.5 text-left border-b border-r border-[#CBD5E1] w-[23%]">
                            Labels <span className="font-normal text-[#64748B]">(keep/update)</span>
                          </th>
                          <th className="px-2.5 py-1.5 text-left border-b border-r-2 border-r-[#CBD5E1] border-b-[#CBD5E1] w-[20%]">
                            Values
                          </th>
                          <th className="px-2.5 py-1.5 text-left border-b border-r border-[#CBD5E1] w-[19%]">
                            Labels
                          </th>
                          <th className="px-2.5 py-1.5 text-left border-b border-[#CBD5E1] w-[38%]">
                            Values <span className="font-normal text-[#64748B]">(use from PDF)</span>
                          </th>
                        </tr>
                      </thead>
                      <tbody>
                        {excelComparisonRows.map(({ snap, field }, idx) => {
                          const isAddrSplitCandidate =
                            Boolean(onSplitAddressFields) &&
                            (field.key === "present_address" || field.key === "present_address_1");
                          const isBranchSplitCandidate =
                            Boolean(onSplitBranchFields) &&
                            (field.key === "branch" || field.key === "branch_code" || field.key === "branch_name");
                          return (
                            <ExtractedFieldRow
                              key={`${snap.cellRef}-${field.key}-${idx}`}
                              field={field}
                              excelSnapshot={snap}
                              showTwoColumnExcel={true}
                              isPicking={pickingFieldKey === field.key}
                              isSelected={selectedFieldKeys.has(field.key)}
                              isExcelLocked={Boolean(
                                lockedExcelCellRefs?.has(snap.cellRef.toUpperCase())
                              )}
                              isPdfExcluded={Boolean(
                                excludedPdfCellRefs?.has(snap.cellRef.toUpperCase())
                              )}
                              isSharedFieldKey={
                                (fieldKeyRowCounts.get(field.key) ?? 0) > 1
                              }
                              onToggleExcelLock={
                                onChangeLockedExcelCellRefs ? handleToggleExcelLock : undefined
                              }
                              onTogglePdfExclude={
                                onChangeExcludedPdfCellRefs ? handleTogglePdfExclude : undefined
                              }
                              remapOptions={remapFieldOptions}
                              onRemapExcelColumn={onRemapExcelColumn}
                              pdfPairs={currentPdf?.pairs}
                              onTeachExcelRowMapping={handleTeachExcelRowMappingCb}
                              onStartTargetedGuidedTeach={handleStartTargetedGuidedTeach}
                              isTaught={taughtKeys.has(field.key)}
                              isCopied={copiedFieldKey === field.key}
                              isHighlighted={highlightField?.key === field.key && leftTab === "preview"}
                              isBoxPickingThis={boxSelectMode && pickingFieldKey === field.key}
                              fieldIssues={issuesByField.get(field.key) || EMPTY_FIELD_ISSUES}
                              onToggleSelect={handleToggleSelectField}
                              onFocusField={handleRowFocusField}
                              onChangeValue={handleRowChangeValue}
                              onRemember={handleRememberClick}
                              onCopy={handleCopyFieldValue}
                              onHighlight={handleRowHighlight}
                              onDrawBox={handleRowDrawBox}
                              onPickToggle={handleStartPicking}
                              onApplySuggestion={handleRowApplySuggestion}
                              onDismissSuggestion={handleRowDismissSuggestion}
                              splitActionLabel={
                                isAddrSplitCandidate
                                  ? "Split L1/L2"
                                  : isBranchSplitCandidate
                                  ? "Split Branch"
                                  : undefined
                              }
                              onSplitAction={
                                isAddrSplitCandidate
                                  ? onSplitAddressFields
                                  : isBranchSplitCandidate
                                  ? onSplitBranchFields
                                  : undefined
                              }
                            />
                          );
                        })}
                      </tbody>
                    </table>
                  </div>

                  {/* Extra Extracted PDF Fields kept separately (never mixed with Excel Data Sheet labels) */}
                  {(remainingPdfFields.length > 0 || unmappedPdfPairs.length > 0) && (
                    <div className="border-t-2 border-[#E2E8F0] bg-[#FAFBFD]">
                      <button
                        type="button"
                        onClick={() => setShowExtraPdfFields((v) => !v)}
                        title="View all extra extracted PDF fields and raw pairs that are not in your Excel Data sheet"
                        className="w-full px-4 py-2.5 flex items-center justify-between text-xs font-medium text-[#334155] hover:bg-[#F1F5F9] transition-colors cursor-pointer"
                      >
                        <span>
                          Extra Extracted PDF Fields — Kept Separate ({remainingPdfFields.filter((f) => f.value.trim() !== "").length + unmappedPdfPairs.length} filled / {remainingPdfFields.length + unmappedPdfPairs.length} total)
                        </span>
                        <span className="text-[11px] font-semibold text-[#0C6B41]">
                          {showExtraPdfFields ? "Hide" : "Show"}
                        </span>
                      </button>
                      {showExtraPdfFields && (
                        <div className="bg-white border-t border-[#E2E8F0]">
                          {remainingPdfFields.length > 0 && (
                            <div className="divide-y divide-[#F1F5F9]">
                              {remainingPdfFields.map((field) => {
                                const isAddrSplitCandidate =
                                  Boolean(onSplitAddressFields) &&
                                  (field.key === "present_address" || field.key === "present_address_1");
                                const isBranchSplitCandidate =
                                  Boolean(onSplitBranchFields) &&
                                  (field.key === "branch" || field.key === "branch_code" || field.key === "branch_name");
                                return (
                                  <ExtractedFieldRow
                                    key={field.fieldId}
                                    field={field}
                                    excelSnapshot={excelCurrentValues[field.key]}
                                    isPicking={pickingFieldKey === field.key}
                                    isSelected={selectedFieldKeys.has(field.key)}
                                    isTaught={taughtKeys.has(field.key)}
                                    isCopied={copiedFieldKey === field.key}
                                    isHighlighted={highlightField?.key === field.key && leftTab === "preview"}
                                    isBoxPickingThis={boxSelectMode && pickingFieldKey === field.key}
                                    fieldIssues={issuesByField.get(field.key) || EMPTY_FIELD_ISSUES}
                                    onToggleSelect={handleToggleSelectField}
                                    onFocusField={handleRowFocusField}
                                    onChangeValue={handleRowChangeValue}
                                    onRemember={handleRememberClick}
                                    onCopy={handleCopyFieldValue}
                                    onHighlight={handleRowHighlight}
                                    onDrawBox={handleRowDrawBox}
                                    onPickToggle={handleStartPicking}
                                    onApplySuggestion={handleRowApplySuggestion}
                                    onDismissSuggestion={handleRowDismissSuggestion}
                                    pdfPairs={currentPdf?.pairs}
                                    onTeachExcelRowMapping={handleTeachExcelRowMappingCb}
                                    onStartTargetedGuidedTeach={handleStartTargetedGuidedTeach}
                                    splitActionLabel={
                                      isAddrSplitCandidate
                                        ? "Split L1/L2"
                                        : isBranchSplitCandidate
                                        ? "Split Branch"
                                        : undefined
                                    }
                                    onSplitAction={
                                      isAddrSplitCandidate
                                        ? onSplitAddressFields
                                        : isBranchSplitCandidate
                                        ? onSplitBranchFields
                                        : undefined
                                    }
                                  />
                                );
                              })}
                            </div>
                          )}
                          {unmappedPdfPairs.length > 0 && (
                            <div className="border-t border-[#E2E8F0] px-4 py-3 bg-[#FAFBFD]">
                              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-1 mb-2">
                                <div className="text-[11px] font-bold uppercase tracking-wider text-[#334155]">
                                  Additional Extracted PDF Labels & Values ({unmappedPdfPairs.length})
                                </div>
                                <span className="text-[10.5px] text-[#64748B]">
                                  Detected fields not matched to Excel — pick an Excel row to assign & remember
                                </span>
                              </div>
                              <div className="border border-[#CBD5E1] rounded-lg overflow-x-auto bg-white shadow-sm">
                                <table className="w-full text-left text-xs border-collapse">
                                  <thead>
                                    <tr className="bg-[#F8FAFC] border-b border-[#CBD5E1] text-[11px] font-semibold text-[#475569]">
                                      <th className="px-3 py-2 w-[30%]">PDF Label</th>
                                      <th className="px-3 py-2 w-[35%]">PDF Value</th>
                                      <th className="px-3 py-2 w-[35%]">Map to Excel Row & Actions</th>
                                    </tr>
                                  </thead>
                                  <tbody className="divide-y divide-[#ECEFF4]">
                                    {unmappedPdfPairs.map((pair, pIdx) => (
                                      <tr key={`${pair.label}-${pair.page}-${pIdx}`} className="hover:bg-[#F8FAFC] transition-colors">
                                        <td className="px-3 py-2 align-middle">
                                          <div className="font-semibold text-[#0F172A] leading-snug">{pair.label}</div>
                                          <div className="text-[10px] text-[#64748B] mt-0.5">
                                            p.{pair.page}{pair.section ? ` · ${pair.section}` : ""}
                                          </div>
                                        </td>
                                        <td className="px-3 py-2 align-middle">
                                          <div dir="auto" className="font-mono text-[12px] text-[#1E293B] break-words">
                                            {pair.value}
                                          </div>
                                        </td>
                                        <td className="px-3 py-2 align-middle">
                                          <div className="flex items-center gap-1.5 flex-wrap">
                                            <select
                                              value=""
                                              onChange={(e) => {
                                                const targetKey = e.target.value;
                                                if (!targetKey) return;
                                                handleTeachExcelRowMappingCb(targetKey, pair.label, pair.value, {
                                                  section: pair.section,
                                                  page: pair.page,
                                                  normX: pair.normX,
                                                  normY: pair.normY,
                                                  normW: pair.normW,
                                                  normH: pair.normH,
                                                });
                                              }}
                                              aria-label={`Map PDF label ${pair.label} to an Excel column`}
                                              className="text-[11px] font-medium text-[#0C6B41] bg-[#EFF7F3] border border-[#B6DEC9] rounded px-2 py-1 hover:bg-[#D7EEE2] transition-colors cursor-pointer outline-none max-w-[200px]"
                                            >
                                              <option value="">Map to Excel row ▾</option>
                                              {excelComparisonRows.map(({ snap }) => (
                                                <option key={`opt-${snap.cellRef}-${snap.fieldKey}`} value={snap.fieldKey}>
                                                  {snap.cellRef}: {snap.header}
                                                </option>
                                              ))}
                                            </select>

                                            {typeof pair.normY === "number" && (
                                              <button
                                                type="button"
                                                onClick={() => {
                                                  setHighlightField({
                                                    fieldId: `extra-${pair.page}-${pair.normY}`,
                                                    key: `extra-${pair.label}-${pIdx}`,
                                                    label: pair.label,
                                                    value: pair.value,
                                                    type: "text",
                                                    source: "heuristic",
                                                    page: pair.page,
                                                    normX: pair.normX,
                                                    normY: pair.normY,
                                                    normW: pair.normW,
                                                    normH: pair.normH,
                                                  });
                                                  if (pair.page) setPageNumber(pair.page);
                                                  setLeftTab("preview");
                                                }}
                                                title={`Show "${pair.label}" highlight on PDF page ${pair.page}`}
                                                className="p-1 rounded text-[#64748B] hover:bg-[#EFF7F3] hover:text-[#0C6B41] transition-colors cursor-pointer"
                                              >
                                                <Eye className="w-3.5 h-3.5" />
                                              </button>
                                            )}

                                            <button
                                              type="button"
                                              onClick={() => handleCopyFieldValue(`extra-${pIdx}`, pair.value)}
                                              title={`Copy "${pair.label}" value to clipboard`}
                                              className="p-1 rounded text-[#64748B] hover:bg-[#F1F5F9] hover:text-[#0C6B41] transition-colors cursor-pointer"
                                            >
                                              {copiedFieldKey === `extra-${pIdx}` ? (
                                                <Check className="w-3.5 h-3.5 text-[#0C6B41]" />
                                              ) : (
                                                <Copy className="w-3.5 h-3.5" />
                                              )}
                                            </button>
                                          </div>
                                        </td>
                                      </tr>
                                    ))}
                                  </tbody>
                                </table>
                              </div>
                            </div>
                          )}
                        </div>
                      )}
                    </div>
                  )}
                </>
              ) : (
                <div className="divide-y divide-[#F1F5F9]">
                {visibleFields.map((field) => {
                  const isAddrSplitCandidate =
                    Boolean(onSplitAddressFields) &&
                    (field.key === "present_address" || field.key === "present_address_1");
                  const isBranchSplitCandidate =
                    Boolean(onSplitBranchFields) &&
                    (field.key === "branch" || field.key === "branch_code" || field.key === "branch_name");
                  return (
                    <ExtractedFieldRow
                      key={field.fieldId}
                      field={field}
                      excelSnapshot={excelCurrentValues[field.key]}
                      isPicking={pickingFieldKey === field.key}
                      isSelected={selectedFieldKeys.has(field.key)}
                      isTaught={taughtKeys.has(field.key)}
                      isCopied={copiedFieldKey === field.key}
                      isHighlighted={highlightField?.key === field.key && leftTab === "preview"}
                      isBoxPickingThis={boxSelectMode && pickingFieldKey === field.key}
                      fieldIssues={issuesByField.get(field.key) || EMPTY_FIELD_ISSUES}
                      onToggleSelect={handleToggleSelectField}
                      onFocusField={handleRowFocusField}
                      onChangeValue={handleRowChangeValue}
                      onRemember={handleRememberClick}
                      onCopy={handleCopyFieldValue}
                      onHighlight={handleRowHighlight}
                      onDrawBox={handleRowDrawBox}
                      onPickToggle={handleStartPicking}
                      onApplySuggestion={handleRowApplySuggestion}
                      onDismissSuggestion={handleRowDismissSuggestion}
                      pdfPairs={currentPdf?.pairs}
                      onTeachExcelRowMapping={handleTeachExcelRowMappingCb}
                      onStartTargetedGuidedTeach={handleStartTargetedGuidedTeach}
                      splitActionLabel={
                        isAddrSplitCandidate
                          ? "Split L1/L2"
                          : isBranchSplitCandidate
                          ? "Split Branch"
                          : undefined
                      }
                      onSplitAction={
                        isAddrSplitCandidate
                          ? onSplitAddressFields
                          : isBranchSplitCandidate
                          ? onSplitBranchFields
                          : undefined
                      }
                    />
                  );
                })}
                </div>
              )}
            </div>

            {/* Clean 3-Zone Footer Actions: Status | Review | Output */}
            <div className="px-4 py-3 border-t border-[#EBF0F5] bg-[#FAFBFD] flex flex-wrap items-center justify-between gap-2.5 shrink-0">
              <div className="text-xs text-[#64748B] min-w-0 truncate flex items-center gap-2 tabular-nums">
                {errCount > 0 ? (
                  <span className="text-[#B42318] font-semibold">
                    {errCount} {errCount === 1 ? "error" : "errors"}
                    {warnCount > 0 ? ` · ${warnCount} review` : ""}
                  </span>
                ) : warnCount > 0 ? (
                  <span className="text-[#B45309] font-semibold">
                    {warnCount} to review
                  </span>
                ) : (
                  <span className="text-[#0C6B41] font-semibold">Validated</span>
                )}
                {matchedExisting && (
                  <>
                    <span aria-hidden="true">·</span>
                    <span className="text-[#B45309] font-medium">
                      Matches {matchedExisting.matchedBy}
                    </span>
                  </>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-2 shrink-0">
                {canUndoFieldEdit && onUndoLastFieldEdit && (
                  <button
                    type="button"
                    onClick={onUndoLastFieldEdit}
                    title="Revert your last field edit or AI Check suggestion."
                    className="sb-btn-secondary sb-btn-compact"
                  >
                    <Undo2 className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>Undo edit</span>
                  </button>
                )}
                <div className="sb-btn-group">
                  <button
                    type="button"
                    onClick={onAiAuditRecord}
                    disabled={isAiAuditing || matchedCount === 0}
                    title="Run the offline Mini Brain checker to catch swapped Name/Account Title/Business fields, CNIC/date errors, mixed addresses, and blank-safety issues."
                    data-accent="true"
                  >
                    {isAiAuditing ? (
                      <Loader2 className="w-3.5 h-3.5 animate-spin" aria-hidden="true" />
                    ) : (
                      <Sparkles className="w-3.5 h-3.5" aria-hidden="true" />
                    )}
                    <span>{isAiAuditing ? "Checking..." : "AI Check"}</span>
                  </button>
                  <button
                    type="button"
                    onClick={onApproveCurrent}
                    disabled={(!hasReadableText && matchedCount === 0) || isCurrentApproved}
                    title={
                      isCurrentApproved
                        ? "Approved by operator"
                        : "Confirm extracted fields before transferring to Excel (Ctrl+Enter)"
                    }
                    data-accent={isCurrentApproved ? "true" : undefined}
                  >
                    <ShieldCheck className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>{isCurrentApproved ? "Approved" : "Approve"}</span>
                  </button>
                  {(excelOrderedFields.length > 0 || matchedExisting) && (
                    <button
                      type="button"
                      onClick={() => setShowCompare((v) => !v)}
                      title="Open side-by-side comparison between your Excel Data Sheet / Master Sheet and the PDF extracted fields so you can pick exact updates."
                    >
                      <GitCompare className="w-3.5 h-3.5" aria-hidden="true" />
                      <span>{matchedExisting && excelOrderedFields.length === 0 ? "Compare & Update" : "Compare"}</span>
                    </button>
                  )}
                </div>

                <span className="sb-divider hidden sm:inline-block" aria-hidden="true" />

                {(() => {
                  const keyBlankCount = currentExtraction
                    ? currentExtraction.fields.filter(
                        (f) =>
                          (f.key === "title_of_account" ||
                            f.key === "identity_no" ||
                            f.key === "date_of_birth" ||
                            f.key === "branch" ||
                            f.key === "account_type") &&
                          !f.value.trim()
                      ).length
                    : 0;
                  const issueCount = issueFieldKeys.size;
                  if (issueCount === 0 && keyBlankCount === 0) return null;
                  const targetMode = issueCount > 0 ? "issues" : "blank";
                  const msg =
                    issueCount > 0 && keyBlankCount > 0
                      ? `${issueCount} ${issueCount === 1 ? "issue" : "issues"}, ${keyBlankCount} key blank`
                      : issueCount > 0
                      ? `${issueCount} ${issueCount === 1 ? "issue" : "issues"}`
                      : `${keyBlankCount} key blank`;
                  return (
                    <button
                      type="button"
                      onClick={() => setFieldFilter(targetMode)}
                      title="Pre-fill check: click to review flagged issues or blank core banking fields (Title, CNIC, DOB, Branch, Account Type) before filling Excel."
                      className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-[#92400E] bg-[#FFFBEB] border border-[#FDE68A] rounded-md hover:bg-[#FEF3C7] transition-colors whitespace-nowrap"
                    >
                      <AlertTriangle className="w-3 h-3 text-[#D97706]" aria-hidden="true" />
                      <span>{msg}</span>
                    </button>
                  );
                })()}

                {activeWorkbookName && onFillActiveWorkbook ? (
                    <button
                    type="button"
                    onClick={() => onFillActiveWorkbook()}
                    disabled={isFillingWorkbook || selectedFieldKeys.size === 0}
                    title={`Fill only checked labels into ${activeWorkbookName}'s Data sheet (unchecked Excel cells stay untouched, no .xlsx file download) and open Forms Preview`}
                    className="sb-btn-primary sb-btn-compact"
                  >
                    {isFillingWorkbook ? (
                      <Loader2 className="w-3.5 h-3.5 animate-spin" aria-hidden="true" />
                    ) : (
                      <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
                    )}
                    <span>{isFillingWorkbook ? "Filling Sheet..." : "Fill Sheet → Preview"}</span>
                  </button>
                ) : onOpenWorkbook ? (
                  <button
                    type="button"
                    onClick={onOpenWorkbook}
                    title="Go to Workbook to upload your multi-sheet .xlsx file so extracted data can fill it directly."
                    className="sb-btn-secondary sb-btn-compact"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>Link Workbook</span>
                  </button>
                ) : null}

                <button
                  type="button"
                  onClick={onOpenSheet}
                  title="Open Master Sheet to review, edit, filter, or export all saved customer rows."
                  className="sb-btn-secondary sb-btn-compact"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
                  <span>Sheet</span>
                </button>

                <button
                  type="button"
                  onClick={() => {
                    onCommitCurrentRow();
                    setJustAdded(true);
                    setTimeout(() => setJustAdded(false), 1800);
                  }}
                  title="Add the checked extracted fields as a new customer row inside Master Sheet."
                  className="sb-btn-primary"
                >
                  {justAdded ? (
                    <>
                      <Check className="w-3.5 h-3.5" aria-hidden="true" />
                      <span>Added</span>
                    </>
                  ) : (
                    <>
                      <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                      <span>Add Row</span>
                    </>
                  )}
                </button>
              </div>
            </div>
          </div>
        </div>
        <BottomResizeHandle
          currentHeight={splitLayout.panelHeight}
          locked={splitLayout.locked}
          onResizeHeight={setSplitPanelHeight}
          minHeight={420}
          maxHeight={1400}
        />
        </div>
      )}

      <AiOptionsDrawer
        open={showAiDrawer}
        onClose={() => setShowAiDrawer(false)}
        aiConfig={aiConfig}
        onChangeAiConfig={onChangeAiConfig}
        fields={activeTemplate.fields}
        customSynonyms={customSynonyms}
        onAddCustomSynonym={onAddCustomSynonym}
        onDeleteCustomSynonym={onDeleteCustomSynonym}
        activeWorkbookName={activeWorkbookName}
      />
    </div>
  );
};
