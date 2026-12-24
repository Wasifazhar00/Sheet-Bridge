import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  BookmarkCheck,
  Check,
  ChevronLeft,
  ChevronRight,
  Copy,
  Crop,
  Crosshair,
  Download,
  Eye,
  FileSpreadsheet,
  FileText,
  GitCompare,
  Globe,
  MousePointerClick,
  Plus,
  Search,
  ShieldCheck,
  SlidersHorizontal,
  Sparkles,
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
  FormKeyValuePair,
  JointAccountMode,
  MasterRow,
  MatchSource,
  ParsedPdfDocument,
  SavedBoxLayoutProfile,
  SavedBoxLayoutRect,
  SheetTemplate,
} from "../types";
import {
  ACCOUNT_PACKET_LABELS,
  type AccountCategory,
  type AccountPacketType,
  type PacketOptionalFlags,
} from "../utils/accountPacketRules";
import { findMatchingMasterRow } from "../utils/extractor";
import { recognizeCanvasOfflineOcr } from "../utils/ocrEngine";
import { renderPdfPageToCanvas } from "../utils/pdfEngine";
import { validateExtractedFields } from "../utils/validation";
import { AiOptionsDrawer } from "./AiOptionsDrawer";
import { CompareUpdatePanel } from "./CompareUpdatePanel";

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
  onCommitCurrentRow: () => void;
  onUpdateExistingRow: (rowId: string, selectedKeys: string[]) => void;
  onOpenSheet: () => void;
  onVerifyOnline: (query: string, context: string) => void;
  selectedFieldKeys: Set<string>;
  onChangeSelectedFieldKeys: (next: Set<string>) => void;
  activeWorkbookName?: string | null;
  onFillActiveWorkbook?: () => void;
  onOpenWorkbook?: () => void;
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
  "iban",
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
  onCommitCurrentRow,
  onUpdateExistingRow,
  onOpenSheet,
  onVerifyOnline,
  selectedFieldKeys,
  onChangeSelectedFieldKeys,
  activeWorkbookName,
  onFillActiveWorkbook,
  onOpenWorkbook,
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
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const previewScrollRef = useRef<HTMLDivElement>(null);
  const highlightBoxRef = useRef<HTMLDivElement>(null);
  const renderSeqRef = useRef(0);
  const [isDragging, setIsDragging] = useState(false);
  const [leftTab, setLeftTab] = useState<"pairs" | "preview" | "text">("pairs");
  const [pageNumber, setPageNumber] = useState(1);
  const [pdfZoom, setPdfZoom] = useState<"fit" | 100 | 125 | 150>("fit");
  const [textFilter, setTextFilter] = useState("");
  const [columnFilter, setColumnFilter] = useState<"all" | "left" | "right">("all");
  const [fieldFilter, setFieldFilter] = useState<"all" | "core" | "filled" | "blank" | "issues">("all");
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
  } | null>(null);
  const [renderError, setRenderError] = useState<string | null>(null);
  const [isRenderingPage, setIsRenderingPage] = useState(false);
  const [justAdded, setJustAdded] = useState(false);
  const [taughtKeys, setTaughtKeys] = useState<Set<string>>(new Set());
  const [showCompare, setShowCompare] = useState(false);
  const [showAiDrawer, setShowAiDrawer] = useState(false);
  const pageWrapRef = useRef<HTMLDivElement>(null);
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
    setFieldFilter("all");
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
  }, [currentPdf?.fileName, currentPdf?.extractedAt]);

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
        try {
          setIsBoxOcrReading(true);
          const scaleFactor = sw < 280 || sh < 80 ? 2 : 1.5;
          const pad = 10;
          const cropCanvas = document.createElement("canvas");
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

  const handleToggleSelectField = (key: string) => {
    const next = new Set(selectedFieldKeys);
    if (next.has(key)) next.delete(key);
    else next.add(key);
    onChangeSelectedFieldKeys(next);
  };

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
    "iban",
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

  const handleQuickSelect = (mode: "all" | "excel" | "core" | "identity" | "account" | "filled" | "none") => {
    if (!currentExtraction) return;
    if (mode === "none") {
      onChangeSelectedFieldKeys(new Set());
      return;
    }
    if (mode === "all") {
      onChangeSelectedFieldKeys(new Set(currentExtraction.fields.map((f) => f.key)));
      return;
    }
    if (mode === "excel" && excelMappedKeys && excelMappedKeys.size > 0) {
      onChangeSelectedFieldKeys(
        new Set(
          currentExtraction.fields
            .filter((f) => f.value.trim() !== "" && excelMappedKeys.has(f.key))
            .map((f) => f.key)
        )
      );
      return;
    }
    if (mode === "filled") {
      onChangeSelectedFieldKeys(
        new Set(currentExtraction.fields.filter((f) => f.value.trim() !== "").map((f) => f.key))
      );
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
  };

  const handleStartPicking = (fieldKey: string) => {
    setGuidedTeachStep("idle");
    setDraftTeach(null);
    if (pickingFieldKey === fieldKey) {
      setPickingFieldKey(null);
    } else {
      setPickingFieldKey(fieldKey);
      setLeftTab(currentPdf && currentPdf.pairs.length > 0 ? "pairs" : "text");
    }
  };

  const handleRememberClick = (field: ExtractedFieldValue) => {
    onTeachField(field);
    setTaughtKeys((prev) => new Set(prev).add(field.key));
  };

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

  const sourceLinePool =
    currentPdf && (columnFilter !== "all" || currentPdf.hasSideBySideColumns)
      ? currentPdf.segments
      : currentPdf?.lines ?? [];

  const filteredLines = sourceLinePool.filter((line) => {
    if (columnFilter !== "all" && line.column !== columnFilter) return false;
    if (!textFilter.trim()) return true;
    return line.text.toLowerCase().includes(textFilter.trim().toLowerCase());
  });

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

  const visibleFields = useMemo(() => {
    if (!currentExtraction) return [];
    if (fieldFilter === "core") return currentExtraction.fields.filter((f) => CORE_BANKING_KEYS.has(f.key));
    if (fieldFilter === "filled") return currentExtraction.fields.filter((f) => f.value.trim() !== "");
    if (fieldFilter === "blank") return currentExtraction.fields.filter((f) => f.value.trim() === "");
    if (fieldFilter === "issues") return currentExtraction.fields.filter((f) => issueFieldKeys.has(f.key));
    return currentExtraction.fields;
  }, [currentExtraction, fieldFilter, issueFieldKeys]);

  const handleCopyFieldValue = async (fieldKey: string, val: string) => {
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
  };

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
      {/* Compact Drop Zone */}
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
              <Upload className="w-5 h-5" aria-hidden="true" />
            </div>
            <div className="min-w-0">
              <h2 className="text-[15px] font-semibold text-[#0F172A]">
                Drop flat PDF files
              </h2>
              <p className="text-xs text-[#64748B] truncate">
                Offline Mini AI extracts tables, forms, English &amp; Urdu locally · Teach corrections once to remember them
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
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              disabled={isProcessing}
              className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] transition-colors whitespace-nowrap disabled:opacity-50"
            >
              <Upload className="w-3.5 h-3.5" aria-hidden="true" />
              {isProcessing ? "Reading PDF..." : "Select PDF"}
            </button>
          </div>
        </div>

        {/* Always-Visible Prominent Batch Mode & Account Mode Bar */}
        <div className="px-5 py-3 border-t border-[#D1FAE5] bg-[#F2FBF6] flex flex-col gap-2.5">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="text-[11px] font-semibold uppercase tracking-wide text-[#065F46] mr-1">
                Batch Mode:
              </span>
              {(
                [
                  { id: "single", label: "Single" },
                  { id: "joint-dependent", label: "Joint / Dependent" },
                  { id: "joint-minor-eos", label: "Joint Minor (E/S)" },
                ] as { id: JointAccountMode; label: string }[]
              ).map((m) => (
                <button
                  key={m.id}
                  type="button"
                  onClick={() => {
                    onChangeJointPacketMode(m.id);
                    if (m.id === "joint-minor-eos") onChangePacketType("joint-minor-eos");
                  }}
                  className={`px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors whitespace-nowrap ${
                    jointPacketMode === m.id
                      ? "bg-[#106C43] text-white border-[#106C43] shadow-sm"
                      : "bg-white text-[#0F172A] border-[#CBD5E1] hover:border-[#106C43]"
                  }`}
                >
                  {m.label}
                </button>
              ))}
            </div>

            <div className="flex flex-wrap items-center gap-1.5">
              <span className="text-[11px] font-semibold uppercase tracking-wide text-[#065F46] mr-1">
                Category:
              </span>
              {(["auto", "current", "saving"] as AccountCategory[]).map((cat) => (
                <button
                  key={cat}
                  type="button"
                  onClick={() => onChangeAccountCategory(cat)}
                  className={`px-2.5 py-1 text-[11px] font-semibold rounded-md border capitalize transition-colors whitespace-nowrap ${
                    accountCategory === cat
                      ? "bg-[#0F172A] text-white border-[#0F172A]"
                      : "bg-white text-[#334155] border-[#CBD5E1] hover:bg-[#F8FAFC]"
                  }`}
                >
                  {cat}
                </button>
              ))}
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="text-[11px] font-semibold uppercase tracking-wide text-[#065F46] mr-1">
                Account Type:
              </span>
              {(["asaan", "business", "salaried", "joint-minor-eos"] as AccountPacketType[]).map(
                (typeKey) => (
                  <button
                    key={typeKey}
                    type="button"
                    onClick={() => onChangePacketType(typeKey)}
                    className={`px-3 py-1 text-[11px] font-semibold rounded-md border transition-colors whitespace-nowrap ${
                      packetType === typeKey
                        ? "bg-[#065F46] text-white border-[#065F46]"
                        : "bg-white text-[#334155] border-[#CBD5E1] hover:border-[#106C43]"
                    }`}
                  >
                    {ACCOUNT_PACKET_LABELS[typeKey]}
                  </button>
                )
              )}
            </div>

            <div className="flex flex-wrap items-center gap-3 text-[11px] text-[#0F172A]">
              <label className="inline-flex items-center gap-1.5 cursor-pointer font-medium">
                <input
                  type="checkbox"
                  checked={packetFlags.signDiffer}
                  onChange={(e) =>
                    onChangePacketFlags({ ...packetFlags, signDiffer: e.target.checked })
                  }
                  className="rounded border-[#CBD5E1] text-[#106C43] focus:ring-[#106C43]"
                />
                Sign Differ
              </label>
              <label className="inline-flex items-center gap-1.5 cursor-pointer font-medium">
                <input
                  type="checkbox"
                  checked={packetFlags.naSignDeclaration}
                  onChange={(e) =>
                    onChangePacketFlags({ ...packetFlags, naSignDeclaration: e.target.checked })
                  }
                  className="rounded border-[#CBD5E1] text-[#106C43] focus:ring-[#106C43]"
                />
                N/A Sign Decl.
              </label>
            </div>
          </div>
        </div>

        <div className="px-5 py-2.5 border-t border-[#ECEFF4] bg-[#FAFBFD] flex flex-wrap items-center justify-between gap-3 text-xs text-[#475569]">
          <div className="flex flex-wrap items-center gap-4">
            <label className="inline-flex items-center gap-2 font-medium text-[#334155]">
              <select
                value={activeTemplate.id}
                onChange={(e) => onSelectTemplate(e.target.value)}
                aria-label="Sheet template"
                className="px-2.5 py-1 text-xs font-medium text-[#0F172A] bg-white border border-[#D4DAE3] rounded-md focus:outline-none focus:ring-2 focus:ring-[#106C43]/30"
              >
                {templates.map((t) => (
                  <option key={t.id} value={t.id}>
                    {t.id === activeTemplate.id && activeWorkbookName
                      ? `${activeWorkbookName} · ${t.fields.length} cols`
                      : `${t.name} (${t.fields.length} cols)`}
                  </option>
                ))}
              </select>
            </label>

            <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={autoDetectTemplate}
                onChange={(e) => onToggleAutoDetect(e.target.checked)}
                className="w-3.5 h-3.5 accent-[#106C43]"
              />
              <span>Auto-detect template</span>
            </label>

            <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={autoAppendRows}
                onChange={(e) => onToggleAutoAppend(e.target.checked)}
                className="w-3.5 h-3.5 accent-[#106C43]"
              />
              <span>Auto-add on drop</span>
            </label>
          </div>

          <div className="flex items-center gap-2 text-[#64748B] tabular-nums">
            {Boolean(excelSyncedColCount) && (
              <>
                <span className="text-[#106C43] font-medium">
                  +{excelSyncedColCount} Excel cols synced
                </span>
                <span aria-hidden="true">·</span>
              </>
            )}
            <span>{learnedCount + customSynonyms.length} synonyms/rules</span>
            <span aria-hidden="true">·</span>
            <span>{rowCount} {rowCount === 1 ? "row" : "rows"}</span>
            <span aria-hidden="true">·</span>
            <button
              type="button"
              onClick={() => setShowAiDrawer(true)}
              className="inline-flex items-center gap-1 text-[#0F172A] font-medium hover:text-[#106C43] whitespace-nowrap"
            >
              <SlidersHorizontal className="w-3 h-3 text-[#106C43]" aria-hidden="true" />
              AI Options ({customSynonyms.length})
            </button>
            {rowCount > 0 && (
              <>
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={onOpenSheet}
                  className="text-[#106C43] font-medium hover:underline whitespace-nowrap"
                >
                  Open sheet
                </button>
              </>
            )}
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
              aria-label="Dismiss error"
              className="p-0.5 text-[#991B1B]/70 hover:text-[#991B1B] shrink-0"
            >
              <X className="w-3.5 h-3.5" aria-hidden="true" />
            </button>
          )}
        </div>
      )}

      {batchNotice && (
        <div className="flex items-center justify-between gap-3 px-4 py-2.5 text-xs text-[#14532D] bg-[#F0FDF4] border border-[#BBF7D0] rounded-md animate-fade-in">
          <span className="flex items-center gap-2 min-w-0">
            <Check className="w-4 h-4 shrink-0" aria-hidden="true" />
            <span className="break-words">{batchNotice}</span>
          </span>
          <div className="flex items-center gap-2.5 shrink-0">
            {canUndoLearn && onUndoLastLearn && (
              <button
                type="button"
                onClick={onUndoLastLearn}
                className="font-semibold text-[#0F172A] hover:underline whitespace-nowrap"
              >
                Undo learn
              </button>
            )}
            <button
              type="button"
              onClick={onOpenSheet}
              className="font-semibold text-[#106C43] hover:underline whitespace-nowrap"
            >
              View Sheet
            </button>
            {onDismissNotice && (
              <button
                type="button"
                onClick={onDismissNotice}
                aria-label="Dismiss notice"
                className="p-0.5 text-[#14532D]/70 hover:text-[#14532D]"
              >
                <X className="w-3.5 h-3.5" aria-hidden="true" />
              </button>
            )}
          </div>
        </div>
      )}

      {/* Compare & Select Update Panel (auto-available when an existing row matches!) */}
      {currentPdf && currentExtraction && matchedExisting && showCompare && (
        <CompareUpdatePanel
          template={activeTemplate}
          existingRow={matchedExisting.row}
          matchedBy={matchedExisting.matchedBy}
          incomingValues={currentExtraction.rowValues}
          sourceFileName={currentPdf.fileName}
          onApplyUpdate={(keys) => {
            onUpdateExistingRow(matchedExisting.row.id, keys);
            setShowCompare(false);
          }}
          onAddAsNewRow={() => {
            onCommitCurrentRow();
            setShowCompare(false);
          }}
          onCancel={() => setShowCompare(false)}
        />
      )}

      {/* Clean Empty State */}
      {!currentPdf && (
        <div className="bg-white border border-[#E2E6EC] rounded-lg px-8 py-16 text-center">
          <div className="w-12 h-12 mx-auto rounded-md bg-[#F1F5F9] text-[#475569] flex items-center justify-center">
            <FileText className="w-6 h-6" aria-hidden="true" />
          </div>
          <h3 className="mt-4 text-lg font-semibold text-[#0F172A]">
            Feed a PDF to fill your sheet
          </h3>
          <p className="mt-2 max-w-md mx-auto text-sm text-[#475569] leading-relaxed">
            Our offline Mini AI reads 2-column and 4-column forms, profile applications, invoices, and bilingual English/Urdu PDFs—then lets you teach corrections and compare before updating Excel.
          </p>
          <div className="mt-6 flex flex-wrap items-center justify-center gap-2.5">
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] transition-colors whitespace-nowrap"
            >
              <Upload className="w-4 h-4" aria-hidden="true" />
              Choose PDF file
            </button>
          </div>
        </div>
      )}

      {/* Main Clean Split Workspace */}
      {currentPdf && currentExtraction && (
        <div className="grid grid-cols-1 xl:grid-cols-12 gap-5 items-stretch">
          {/* Left Panel: Structured Form Pairs / Page View / Raw Lines */}
          <div className="xl:col-span-5 bg-white border border-[#E2E6EC] rounded-lg flex flex-col min-w-0">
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
              <div className="mx-4 mt-3 px-3 py-2 text-xs text-[#14532D] bg-[#F2FBF6] border border-[#BBF7D0] rounded-md flex items-center justify-between gap-2">
                <span>
                  Scanned PDF · Offline EN+UR OCR
                  {typeof currentPdf.ocrConfidence === "number" && (
                    <span className="ml-1.5 font-mono tabular-nums text-[#106C43]">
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
              <div className="mx-4 mt-3 flex items-center justify-between text-xs text-[#106C43] bg-[#ECFDF3] px-3 py-2 rounded-md">
                <span>
                  Click any {leftTab === "preview" ? "highlighted PDF region" : leftTab === "pairs" ? "pair" : "line"} below to teach{" "}
                  <strong>
                    {activeTemplate.fields.find((f) => f.key === pickingFieldKey)?.label}
                  </strong>
                </span>
                <button
                  type="button"
                  onClick={() => setPickingFieldKey(null)}
                  className="font-semibold hover:underline"
                >
                  Cancel
                </button>
              </div>
            )}

            {(guidedTeachStep === "pick-label" || guidedTeachStep === "pick-value") && (
              <div className="mx-4 mt-3 flex items-center justify-between gap-2 text-xs text-[#106C43] bg-[#ECFDF3] border border-[#BBF7D0] px-3 py-2 rounded-md">
                <span>
                  {guidedTeachStep === "pick-label"
                    ? leftTab === "pairs"
                      ? "Step 1: Click any Form Pair to capture its label and value"
                      : leftTab === "preview"
                      ? "Step 1: Click any highlighted region on the PDF page"
                      : "Step 1: Click the Label line in the PDF"
                    : `Step 2: Now click the Value for "${draftTeach?.sourceLabel}"`}
                </span>
                <button
                  type="button"
                  onClick={() => {
                    setGuidedTeachStep("idle");
                    setDraftTeach(null);
                  }}
                  className="font-semibold hover:underline shrink-0"
                >
                  Cancel
                </button>
              </div>
            )}

            {leftTab === "preview" ? (
              <div className="flex-1 flex flex-col">
                <div className="px-4 py-2 border-b border-[#ECEFF4] bg-[#FAFBFD] flex flex-wrap items-center justify-between gap-2 text-[11px]">
                  <div className="flex items-center gap-1">
                    <span className="text-[#64748B] mr-1">Zoom:</span>
                    {(["fit", 100, 125, 150] as const).map((z) => (
                      <button
                        key={String(z)}
                        type="button"
                        onClick={() => setPdfZoom(z)}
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
                          ? "bg-[#106C43] text-white border-[#106C43] shadow-sm"
                          : "bg-[#ECFDF3] text-[#065F46] border-[#6EE7B7] hover:bg-[#D1FAE5]"
                      }`}
                    >
                      <Crop className="w-3.5 h-3.5" aria-hidden="true" />
                      {boxSelectMode ? "Drawing box..." : "Draw Box on PDF"}
                    </button>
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
                      className="p-1 text-[#475569] border border-[#E2E6EC] rounded bg-white hover:bg-[#F8FAFC]"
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
                      className="p-1 text-[#475569] border border-[#E2E6EC] rounded bg-white hover:bg-[#F8FAFC] disabled:opacity-40"
                    >
                      <ZoomIn className="w-3 h-3" />
                    </button>
                  </div>
                </div>

                {boxSelectMode && !capturedBox && (
                  <div className="px-4 py-1.5 bg-[#ECFDF3] border-b border-[#BBF7D0] text-[11px] text-[#14532D] flex items-center justify-between gap-2">
                    <span>Click and drag a box anywhere on this PDF page to capture missing text.</span>
                    <button
                      type="button"
                      onClick={() => setBoxSelectMode(false)}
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
                          className="inline-flex items-center gap-1 px-1.5 py-0.5 bg-white border border-[#E2E6EC] rounded"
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
                  <div className="px-4 py-2.5 bg-[#F2FBF6] border-b border-[#BBF7D0] space-y-2 text-xs">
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
                          className="px-2 py-1 text-[11px] text-[#475569] hover:text-[#0F172A]"
                        >
                          Cancel
                        </button>
                        <button
                          type="button"
                          onClick={() => handleApplyCapturedBox(false)}
                          className="px-2.5 py-1 text-[11px] font-medium bg-white border border-[#D4DAE3] text-[#0F172A] rounded hover:bg-[#F8FAFC]"
                        >
                          Apply
                        </button>
                        <button
                          type="button"
                          onClick={() => handleApplyCapturedBox(true)}
                          className="px-2.5 py-1 text-[11px] font-medium bg-[#106C43] text-white rounded hover:bg-[#0D5A37]"
                        >
                          Apply &amp; Learn
                        </button>
                      </div>
                    </div>
                  </div>
                )}

                <div
                  ref={previewScrollRef}
                  className="flex-1 overflow-auto bg-[#F1F5F9] p-4 flex items-start justify-center min-h-[460px] max-h-[650px]"
                >
                  {renderError ? (
                    <div className="p-6 text-xs text-[#64748B] text-center">{renderError}</div>
                  ) : (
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
                        className={`bg-white shadow-sm border border-[#E2E6EC] h-auto block transition-opacity duration-150 ${
                          pdfZoom === "fit" ? "max-w-full" : ""
                        } ${isRenderingPage ? "opacity-45" : "opacity-100"}`}
                      />
                      {boxSelectMode && dragBoxStart && dragBoxCurr && (
                        <div
                          className="pointer-events-none absolute border-2 border-dashed border-[#106C43] bg-[#106C43]/15 z-20"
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
                          className="pointer-events-none absolute border-2 border-[#106C43] bg-[#106C43]/20 z-20"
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
                          <span className="px-3 py-1.5 text-xs font-medium text-[#0F172A] bg-white/95 border border-[#E2E6EC] rounded-md shadow-sm tabular-nums">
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
                                    ? "border border-[#106C43]/55 bg-[#106C43]/10 hover:bg-[#106C43]/25 cursor-crosshair"
                                    : "border border-transparent hover:border-[#106C43]/40 hover:bg-[#106C43]/8 cursor-default"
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
                              className="pointer-events-none absolute rounded-sm border-2 border-[#106C43] bg-[#106C43]/15 z-10"
                              style={{
                                left: `${leftPct.toFixed(2)}%`,
                                width: `${widthPct.toFixed(2)}%`,
                                top: `${topPct.toFixed(2)}%`,
                                height: `${heightPct.toFixed(2)}%`,
                              }}
                            >
                              <span className="absolute -top-5 left-0 px-1.5 py-0.5 text-[10px] font-semibold bg-[#106C43] text-white rounded whitespace-nowrap shadow-sm tabular-nums">
                                {highlightField.label}
                                {typeof highlightField.ocrConfidence === "number"
                                  ? ` · ${highlightField.ocrConfidence}% OCR`
                                  : ""}
                              </span>
                            </div>
                          );
                        })()}
                    </div>
                  )}
                </div>
                {currentPdf.pageCount > 1 && (
                  <div className="px-4 py-2 border-t border-[#ECEFF4] flex items-center justify-between text-xs text-[#475569]">
                    <button
                      type="button"
                      onClick={() => setPageNumber((p) => Math.max(1, p - 1))}
                      disabled={pageNumber <= 1}
                      className="inline-flex items-center gap-1 px-2 py-1 border border-[#D4DAE3] rounded hover:bg-[#F8FAFC] disabled:opacity-40"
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
                      className="inline-flex items-center gap-1 px-2 py-1 border border-[#D4DAE3] rounded hover:bg-[#F8FAFC] disabled:opacity-40"
                    >
                      Next
                      <ChevronRight className="w-3.5 h-3.5" />
                    </button>
                  </div>
                )}
              </div>
            ) : (
              <div className="flex-1 flex flex-col min-h-[460px] max-h-[650px]">
                <div className="px-4 py-2.5 border-b border-[#ECEFF4] flex flex-wrap items-center gap-2">
                  <div className="relative flex-1 min-w-[140px]">
                    <Search className="w-3.5 h-3.5 text-[#64748B] absolute left-2.5 top-1/2 -translate-y-1/2" aria-hidden="true" />
                    <input
                      type="text"
                      dir="auto"
                      value={textFilter}
                      onChange={(e) => setTextFilter(e.target.value)}
                      placeholder={leftTab === "pairs" ? "Filter labels or values..." : "Filter lines..."}
                      className="w-full pl-8 pr-2.5 py-1.5 text-xs bg-[#F8FAFC] border border-[#D4DAE3] rounded-md focus:outline-none focus:ring-2 focus:ring-[#106C43]/30"
                    />
                  </div>
                  {leftTab === "text" && currentPdf.hasSideBySideColumns && (
                    <div className="flex items-center gap-0.5 p-0.5 bg-[#F1F5F9] rounded-md shrink-0">
                      {(["all", "left", "right"] as const).map((side) => (
                        <button
                          key={side}
                          type="button"
                          onClick={() => setColumnFilter(side)}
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
                          className={`w-full text-left px-4 py-2 transition-colors ${
                            isAnyPickMode
                              ? "hover:bg-[#ECFDF3] cursor-crosshair"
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
                        className={`w-full text-left px-4 py-2 flex items-start gap-2.5 text-xs transition-colors ${
                          isAnyPickMode
                            ? "hover:bg-[#ECFDF3] cursor-crosshair"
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

          {/* Right Panel: Clean Extracted Fields with Inline Teach & Remember */}
          <div className="xl:col-span-7 bg-white border border-[#E2E6EC] rounded-lg flex flex-col min-w-0">
            <div className="px-4 py-3 border-b border-[#ECEFF4] space-y-2.5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-3 min-w-0">
                  <div>
                    <h3 className="text-sm font-semibold text-[#0F172A]">
                      Extracted fields
                    </h3>
                    <p className="text-xs text-[#64748B] tabular-nums">
                      {matchedCount} of {totalFieldCount} filled
                      <span className="mx-1.5" aria-hidden="true">·</span>
                      <span className="text-[#106C43] font-medium">
                        {selectedFieldKeys.size} selected
                      </span>
                    </p>
                  </div>
                  {batchPosition && batchPosition.total > 1 && onStepBatch && (
                    <div className="inline-flex items-center gap-1 px-1.5 py-0.5 bg-[#F1F5F9] rounded-md text-[11px] font-mono text-[#334155] shrink-0">
                      <button
                        type="button"
                        onClick={() => onStepBatch(-1)}
                        disabled={batchPosition.index <= 0}
                        title="Previous queued PDF (Alt+←)"
                        aria-label="Previous queued PDF"
                        className="p-0.5 rounded hover:bg-white disabled:opacity-35"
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
                        className="p-0.5 rounded hover:bg-white disabled:opacity-35"
                      >
                        <ChevronRight className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  )}
                </div>

                <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                  <button
                    type="button"
                    onClick={onAiReadForm}
                    disabled={isAiReading || (!currentPdf.hasTextLayer && currentPdf.lines.length === 0)}
                    title="Re-run offline semantic matcher & Excel column alignment (zero internet required)"
                    className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-[11px] font-medium rounded-md border border-[#CBD5E1] bg-white text-[#0F172A] hover:bg-[#F8FAFC] transition-colors whitespace-nowrap shrink-0 disabled:opacity-50"
                  >
                    <Sparkles className="w-3.5 h-3.5 text-[#106C43]" aria-hidden="true" />
                    {isAiReading ? "Reading..." : "AI Re-Read"}
                  </button>

                  <button
                    type="button"
                    onClick={onDeepRescueFields}
                    disabled={!currentPdf.hasTextLayer && currentPdf.lines.length === 0}
                    title="Scan unmatched PDF boxes & gazetteer values for missing fields and show clickable preview suggestions"
                    className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-[11px] font-medium rounded-md border border-[#CBD5E1] bg-white text-[#0F172A] hover:bg-[#F8FAFC] transition-colors whitespace-nowrap shrink-0 disabled:opacity-50"
                  >
                    <Search className="w-3.5 h-3.5 text-[#106C43]" aria-hidden="true" />
                    Deep Rescue
                  </button>

                  <button
                    type="button"
                    onClick={() => setShowAiDrawer(true)}
                    title="Open AI Mini Tools settings, interactive synonym tester, and custom synonym glossary"
                    className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-[11px] font-medium rounded-md border border-[#CBD5E1] bg-white text-[#0F172A] hover:bg-[#F8FAFC] transition-colors whitespace-nowrap shrink-0"
                  >
                    <SlidersHorizontal className="w-3.5 h-3.5 text-[#106C43]" aria-hidden="true" />
                    AI Tools
                  </button>

                  <button
                    type="button"
                    onClick={handleStartGuidedTeach}
                    className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 text-[11px] font-medium rounded-md border transition-colors whitespace-nowrap shrink-0 ${
                      guidedTeachStep !== "idle"
                        ? "bg-[#106C43] text-white border-[#106C43]"
                        : "bg-white text-[#106C43] border-[#BBF7D0] hover:bg-[#ECFDF3]"
                    }`}
                  >
                    <MousePointerClick className="w-3.5 h-3.5" aria-hidden="true" />
                    {guidedTeachStep !== "idle" ? "Cancel Teach" : "Teach Label → Value"}
                  </button>

                  <div className="flex items-center gap-0.5 p-0.5 bg-[#F1F5F9] rounded-md shrink-0">
                    {(["all", "core", "filled", "blank", "issues"] as const).map((mode) => (
                      <button
                        key={mode}
                        type="button"
                        onClick={() => setFieldFilter(mode)}
                        className={`px-2 py-1 text-[11px] font-medium rounded transition-colors whitespace-nowrap ${
                          fieldFilter === mode
                            ? "bg-white text-[#0F172A] shadow-sm"
                            : mode === "issues" && issueFieldKeys.size > 0
                            ? "text-[#991B1B] hover:text-[#7F1D1D]"
                            : "text-[#475569] hover:text-[#0F172A]"
                        }`}
                      >
                        {mode === "all"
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

              {/* Easy quick-select links & instant formatting helpers for Excel filling */}
              <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 text-[11px] text-[#64748B]">
                <span>Select:</span>
                {excelMappedKeys && excelMappedKeys.size > 0 && (
                  <>
                    <button
                      type="button"
                      onClick={() => handleQuickSelect("excel")}
                      title="Select only fields required by the active Excel Data sheet that have a value in this PDF"
                      className="text-[#106C43] font-semibold hover:underline"
                    >
                      Excel matched
                    </button>
                    <span aria-hidden="true">·</span>
                  </>
                )}
                <button
                  type="button"
                  onClick={() => handleQuickSelect("core")}
                  className="text-[#106C43] font-medium hover:underline"
                >
                  Core
                </button>
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={() => handleQuickSelect("identity")}
                  className="text-[#334155] font-medium hover:underline"
                >
                  Identity
                </button>
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={() => handleQuickSelect("account")}
                  className="text-[#334155] font-medium hover:underline"
                >
                  Account
                </button>
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={() => handleQuickSelect("filled")}
                  className="text-[#334155] font-medium hover:underline"
                >
                  Filled
                </button>
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={() => handleQuickSelect("all")}
                  className="text-[#334155] font-medium hover:underline"
                >
                  All
                </button>
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={() => handleQuickSelect("none")}
                  className="text-[#64748B] hover:text-[#0F172A] hover:underline"
                >
                  None
                </button>
                {onToggleAutoSelectExcelOnly && excelMappedKeys && excelMappedKeys.size > 0 && (
                  <>
                    <span aria-hidden="true">·</span>
                    <label
                      className="inline-flex items-center gap-1 text-[#0F172A] cursor-pointer select-none"
                      title="Automatically check only fields matching your active Excel Data sheet columns found in the PDF. Other extracted fields stay unchecked."
                    >
                      <input
                        type="checkbox"
                        checked={autoSelectExcelOnly}
                        onChange={(e) => onToggleAutoSelectExcelOnly(e.target.checked)}
                        className="w-3 h-3 accent-[#106C43]"
                      />
                      <span>Auto-select Excel matches only</span>
                    </label>
                  </>
                )}
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={onNormalizeFields}
                  title="Format CNIC dashes, uppercase IBAN & Latin names/addresses, standardize DD-MM-YYYY dates, normalize +92 mobile to 03..., and clean Urdu OCR spacing/punctuation"
                  className="inline-flex items-center gap-1 text-[#0F172A] font-medium hover:text-[#106C43]"
                >
                  <Wand2 className="w-3 h-3" aria-hidden="true" />
                  Clean format
                </button>
                <span aria-hidden="true">·</span>
                <label className="inline-flex items-center gap-1 cursor-pointer select-none text-[#0F172A] font-medium">
                  <input
                    type="checkbox"
                    checked={aiConfig.autoLearnSingleEdit}
                    onChange={(e) =>
                      onChangeAiConfig({ ...aiConfig, autoLearnSingleEdit: e.target.checked })
                    }
                    className="w-3 h-3 accent-[#106C43]"
                  />
                  <span>Auto-learn edits</span>
                </label>
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={handleCopySummary}
                  disabled={selectedFieldKeys.size === 0}
                  title="Copy selected fields as a clean text summary"
                  className="inline-flex items-center gap-1 text-[#0F172A] font-medium hover:text-[#106C43] disabled:opacity-40"
                >
                  {copiedSummary ? (
                    <>
                      <Check className="w-3 h-3 text-[#106C43]" aria-hidden="true" />
                      Copied
                    </>
                  ) : (
                    <>
                      <Copy className="w-3 h-3" aria-hidden="true" />
                      Copy summary
                    </>
                  )}
                </button>
                <span className="ml-auto inline-flex items-center gap-1.5">
                  <span>Role:</span>
                  <select
                    value={applicantRole}
                    onChange={(e) => onChangeApplicantRole(e.target.value as ApplicantRole)}
                    aria-label="Applicant Role"
                    className="px-1.5 py-0.5 text-[11px] font-medium text-[#0F172A] bg-white border border-[#D4DAE3] rounded"
                  >
                    <option value="Primary Applicant">Primary Applicant</option>
                    <option value="Joint Applicant 2">Joint Applicant 2</option>
                    <option value="Joint Applicant 3">Joint Applicant 3</option>
                    <option value="Authorized Signatory">Authorized Signatory</option>
                  </select>
                </span>
              </div>
            </div>

            {/* Guided 2-Step Teach Confirmation Card */}
            {guidedTeachStep === "confirm" && draftTeach && (
              <div className="mx-4 mt-3 p-3.5 bg-[#F2FBF6] border border-[#BBF7D0] rounded-md space-y-2.5">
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
                  </div>
                </div>
                <div className="flex justify-end">
                  <button
                    type="button"
                    onClick={handleConfirmDraftTeach}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37]"
                  >
                    <BookmarkCheck className="w-3.5 h-3.5" aria-hidden="true" />
                    Save &amp; Remember
                  </button>
                </div>
              </div>
            )}

            {/* AI Second-Opinion Audit Findings Panel */}
            {aiAuditResult && (
              <div className="mx-4 mt-3 p-3 bg-[#FAFBFD] border border-[#CBD5E1] rounded-md space-y-2">
                <div className="flex items-start justify-between gap-2">
                  <div className="flex items-start gap-2 min-w-0">
                    <Sparkles className="w-3.5 h-3.5 text-[#106C43] mt-0.5 shrink-0" aria-hidden="true" />
                    <div className="min-w-0">
                      <span className="text-xs font-semibold text-[#0F172A] block">
                        Offline AI Check
                        <span className="ml-2 font-normal text-[#64748B] tabular-nums">
                          {aiAuditResult.findings.length}{" "}
                          {aiAuditResult.findings.length === 1 ? "item" : "items"} · local only
                        </span>
                      </span>
                      <p className="text-[11px] text-[#475569] leading-snug">
                        {aiAuditResult.verdict}
                      </p>
                    </div>
                  </div>
                  <div className="flex items-center gap-1.5 shrink-0">
                    {aiAuditResult.findings.filter((f) => f.suggestedValue && f.fieldKey).length > 1 && (
                      <button
                        type="button"
                        onClick={onApplyAllAiSuggestions}
                        className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-white bg-[#106C43] rounded hover:bg-[#0D5A37] transition-colors whitespace-nowrap"
                      >
                        <Check className="w-3 h-3" aria-hidden="true" />
                        Apply all
                      </button>
                    )}
                    <button
                      type="button"
                      onClick={onDismissAiAudit}
                      aria-label="Dismiss AI Check findings"
                      className="p-1 text-[#64748B] hover:text-[#0F172A] rounded"
                    >
                      <X className="w-3.5 h-3.5" aria-hidden="true" />
                    </button>
                  </div>
                </div>

                {aiAuditResult.findings.length > 0 && (
                  <div className="divide-y divide-[#E2E6EC] border-t border-[#E2E6EC] pt-1.5 max-h-[200px] overflow-auto">
                    {aiAuditResult.findings.map((finding, idx) => {
                      const fieldLabel =
                        activeTemplate.fields.find((f) => f.key === finding.fieldKey)?.label ||
                        finding.fieldKey;
                      const severityTag =
                        finding.severity === "error"
                          ? { label: "Error", cls: "text-[#B91C1C]" }
                          : finding.severity === "warning"
                          ? { label: "Review", cls: "text-[#B45309]" }
                          : { label: "Info", cls: "text-[#106C43]" };
                      return (
                        <div
                          key={`${finding.fieldKey}-${idx}`}
                          className="py-2 flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-[11px]"
                        >
                          <div className="min-w-0 space-y-0.5">
                            <div className="flex items-center gap-1.5">
                              <span className={`font-semibold uppercase tracking-wide text-[10px] shrink-0 ${severityTag.cls}`}>
                                [{severityTag.label}]
                              </span>
                              <span className="font-semibold text-[#0F172A]">
                                {finding.title}
                              </span>
                              <span className="text-[#64748B] truncate">
                                · {fieldLabel}
                              </span>
                            </div>
                            <p className="text-[#475569] leading-snug">
                              {finding.detail}
                            </p>
                            {finding.suggestedValue && (
                              <p className="text-[#106C43] font-mono pl-3 truncate">
                                Suggest: {finding.suggestedValue}
                              </p>
                            )}
                          </div>
                          {finding.suggestedValue && finding.fieldKey && (
                            <button
                              type="button"
                              onClick={() =>
                                onApplyAiSuggestion(finding.fieldKey, finding.suggestedValue!)
                              }
                              className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-[#106C43] bg-[#ECFDF3] border border-[#BBF7D0] rounded hover:bg-[#D1FAE5] transition-colors whitespace-nowrap shrink-0 self-start sm:self-center"
                            >
                              <Check className="w-3 h-3" aria-hidden="true" />
                              Apply
                            </button>
                          )}
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            )}

            <div className="flex-1 overflow-auto divide-y divide-[#F1F5F9] max-h-[540px]">
              {visibleFields.map((field) => {
                  const isPicking = pickingFieldKey === field.key;
                  const isSelected = selectedFieldKeys.has(field.key);
                  const isEdited = field.value !== (field.originalValue ?? "");
                  const isTaught = taughtKeys.has(field.key);
                  const fieldIssues = issuesByField.get(field.key) || [];
                  const hasError = fieldIssues.some((i) => i.severity === "error");
                  const hasWarning = fieldIssues.some((i) => i.severity === "warning");
                  const canHighlight =
                    typeof field.page === "number" && typeof field.normY === "number";
                  const showRemember =
                    Boolean(field.sourceLabel || typeof field.normY === "number") &&
                    (isEdited || field.source === "manual") &&
                    !isTaught;

                  const canVerify =
                    field.value &&
                    (field.key.includes("vendor") ||
                      field.key.includes("currency") ||
                      field.key.includes("iban"));

                  return (
                    <div
                      key={field.fieldId}
                      className={`px-4 py-2 flex flex-col gap-1 ${
                        isPicking
                          ? "bg-[#F2FBF6]"
                          : hasError
                          ? "bg-[#FEF2F2]/60"
                          : !isSelected
                          ? "opacity-60"
                          : ""
                      }`}
                    >
                      <div className="flex flex-col sm:flex-row sm:items-center gap-2">
                        <div className="sm:w-48 shrink-0 flex items-center gap-2.5 min-w-0">
                          <input
                            type="checkbox"
                            checked={isSelected}
                            onChange={() => handleToggleSelectField(field.key)}
                            aria-label={`Include ${field.label}`}
                            className="w-3.5 h-3.5 accent-[#106C43] shrink-0 cursor-pointer"
                          />
                          <div className="min-w-0">
                            <span className="text-xs font-medium text-[#0F172A] block truncate">
                              {field.label}
                            </span>
                            <span
                              title={field.aiReason || undefined}
                              className={`text-[11px] block truncate tabular-nums ${
                                hasError
                                  ? "text-[#991B1B] font-medium"
                                  : hasWarning
                                  ? "text-[#B45309] font-medium"
                                  : field.source === "learned" || field.source === "mini-ai"
                                  ? "text-[#106C43] font-medium"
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
                          </div>
                        </div>

                    <div className="flex-1 flex items-center gap-1.5 min-w-0">
                      <input
                        type="text"
                        dir="auto"
                        value={field.value}
                        onFocus={() => {
                          if (typeof field.page === "number" && typeof field.normY === "number") {
                            setHighlightField(field);
                            setPageNumber(field.page);
                          }
                        }}
                        onChange={(e) => onUpdateFieldValue(field.key, e.target.value)}
                        placeholder="—"
                        className={`flex-1 min-w-0 px-2.5 py-1.5 text-xs font-mono border rounded-md focus:outline-none focus:ring-2 focus:ring-[#106C43]/30 ${
                          field.source === "learned" || field.source === "mini-ai"
                            ? "border-[#BBF7D0] bg-[#F7FEF9] text-[#0F172A]"
                            : "border-[#E2E6EC] bg-white text-[#0F172A]"
                        } ${
                          field.type === "currency" || field.type === "number"
                            ? "tabular-nums text-right"
                            : "text-start"
                        }`}
                      />

                      {showRemember && (
                        <button
                          type="button"
                          onClick={() => handleRememberClick(field)}
                          title="Save this label mapping so future PDFs extract accurately"
                          className="inline-flex items-center gap-1 px-2 py-1.5 text-[11px] font-medium text-[#106C43] bg-[#ECFDF3] rounded-md hover:bg-[#D1FAE5] transition-colors whitespace-nowrap shrink-0"
                        >
                          <BookmarkCheck className="w-3.5 h-3.5" aria-hidden="true" />
                          Remember
                        </button>
                      )}

                      {isTaught && (
                        <span className="text-[11px] font-medium text-[#106C43] whitespace-nowrap shrink-0 px-1">
                          Saved
                        </span>
                      )}

                      {field.value.trim() !== "" && (
                        <button
                          type="button"
                          title={copiedFieldKey === field.key ? "Copied!" : `Copy ${field.label}`}
                          onClick={() => handleCopyFieldValue(field.key, field.value)}
                          className="p-1.5 rounded-md border bg-white text-[#64748B] border-[#E2E6EC] hover:bg-[#F8FAFC] hover:text-[#106C43] transition-colors shrink-0"
                          aria-label={`Copy ${field.label}`}
                        >
                          {copiedFieldKey === field.key ? (
                            <Check className="w-3.5 h-3.5 text-[#106C43]" />
                          ) : (
                            <Copy className="w-3.5 h-3.5" />
                          )}
                        </button>
                      )}

                      {canHighlight && (
                        <button
                          type="button"
                          title={`Highlight on PDF page ${field.page}`}
                          onClick={() => {
                            setHighlightField(field);
                            setPageNumber(field.page!);
                            setLeftTab("preview");
                          }}
                          className={`p-1.5 rounded-md border transition-colors shrink-0 ${
                            highlightField?.key === field.key && leftTab === "preview"
                              ? "bg-[#ECFDF3] text-[#106C43] border-[#BBF7D0]"
                              : "bg-white text-[#64748B] border-[#E2E6EC] hover:bg-[#F8FAFC] hover:text-[#106C43]"
                          }`}
                          aria-label={`Show ${field.label} on PDF`}
                        >
                          <Eye className="w-3.5 h-3.5" />
                        </button>
                      )}

                      <button
                        type="button"
                        title="Draw a selection box directly on the PDF page for this field"
                        onClick={() => {
                          setLeftTab("preview");
                          setPickingFieldKey(field.key);
                          setBoxSelectMode(true);
                          setCapturedBox(null);
                          setDragBoxStart(null);
                          setDragBoxCurr(null);
                          if (field.page) setPageNumber(field.page);
                        }}
                        className={`p-1.5 rounded-md border transition-colors shrink-0 ${
                          boxSelectMode && pickingFieldKey === field.key
                            ? "bg-[#106C43] text-white border-[#106C43]"
                            : "bg-white text-[#106C43] border-[#A7F3D0] hover:bg-[#ECFDF3]"
                        }`}
                        aria-label={`Draw box for ${field.label}`}
                      >
                        <Crop className="w-3.5 h-3.5" />
                      </button>

                      <button
                        type="button"
                        title="Pick right value from Form Pairs / Lines to teach"
                        onClick={() => handleStartPicking(field.key)}
                        className={`p-1.5 rounded-md border transition-colors shrink-0 ${
                          isPicking
                            ? "bg-[#106C43] text-white border-[#106C43]"
                            : "bg-white text-[#64748B] border-[#E2E6EC] hover:bg-[#F8FAFC] hover:text-[#0F172A]"
                        }`}
                        aria-label={`Teach ${field.label}`}
                      >
                        <Crosshair className="w-3.5 h-3.5" />
                      </button>

                      {canVerify && (
                        <button
                          type="button"
                          title="Verify online with Search Grounding"
                          onClick={() =>
                            onVerifyOnline(
                              field.key.includes("currency")
                                ? `Current exchange rate for ${field.value} to USD`
                                : field.key.includes("iban")
                                ? `Verify format and checksum for IBAN ${field.value}`
                                : `Verify company details for ${field.value}`,
                              `${currentPdf.fileName} — ${field.label}: ${field.value}`
                            )
                          }
                          className="p-1.5 rounded-md border bg-white text-[#64748B] border-[#E2E6EC] hover:bg-[#F8FAFC] hover:text-[#106C43] transition-colors shrink-0"
                          aria-label={`Verify ${field.label} online`}
                        >
                          <Globe className="w-3.5 h-3.5" />
                        </button>
                      )}
                      </div>
                      </div>

                      {field.aiSuggestion && (
                        <div className="sm:pl-[200px] flex flex-wrap items-center justify-between gap-2 px-2.5 py-1.5 bg-[#F7FEF9] border border-[#BBF7D0] rounded text-[11px]">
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
                              onClick={() => onApplyFieldSuggestion(field.key)}
                              className="inline-flex items-center gap-1 px-2 py-0.5 text-[11px] font-medium text-white bg-[#106C43] rounded hover:bg-[#0D5A37] whitespace-nowrap"
                            >
                              <Check className="w-3 h-3" aria-hidden="true" />
                              Apply
                            </button>
                            <button
                              type="button"
                              onClick={() => onDismissFieldSuggestion(field.key)}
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
              })}
            </div>

            {/* Clean Footer Actions with Validation & Operator Approval Gate */}
            <div className="px-4 py-3 border-t border-[#ECEFF4] bg-[#FAFBFD] flex flex-wrap items-center justify-between gap-2.5">
              <div className="text-xs text-[#64748B] min-w-0 truncate flex items-center gap-2">
                {errCount > 0 ? (
                  <span className="text-[#991B1B] font-medium">
                    {errCount} {errCount === 1 ? "error" : "errors"}
                    {warnCount > 0 ? ` · ${warnCount} review` : ""}
                  </span>
                ) : warnCount > 0 ? (
                  <span className="text-[#B45309] font-medium">
                    {warnCount} to review
                  </span>
                ) : (
                  <span className="text-[#106C43] font-medium">Validated</span>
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
                <button
                  type="button"
                  onClick={onAiAuditRecord}
                  disabled={isAiAuditing || matchedCount === 0}
                  title="Run local offline Mini AI checker (ID format, spacing typos, IBAN checksum)"
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium rounded-md border border-[#CBD5E1] bg-white text-[#0F172A] hover:bg-[#F1F5F9] transition-colors whitespace-nowrap disabled:opacity-50"
                >
                  <Sparkles className="w-3.5 h-3.5 text-[#106C43]" aria-hidden="true" />
                  {isAiAuditing ? "Checking..." : "AI Check"}
                </button>

                <button
                  type="button"
                  onClick={onApproveCurrent}
                  disabled={(!hasReadableText && matchedCount === 0) || isCurrentApproved}
                  title={
                    isCurrentApproved
                      ? "Approved by operator"
                      : "Confirm extracted fields before transferring to Excel"
                  }
                  className={`inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium rounded-md border transition-colors whitespace-nowrap disabled:opacity-65 ${
                    isCurrentApproved
                      ? "bg-[#ECFDF3] text-[#106C43] border-[#BBF7D0]"
                      : "bg-white text-[#0F172A] border-[#CBD5E1] hover:bg-[#F1F5F9]"
                  }`}
                >
                  <ShieldCheck className="w-3.5 h-3.5" aria-hidden="true" />
                  {isCurrentApproved ? "Approved" : "Approve"}
                </button>

                {matchedExisting && (
                  <button
                    type="button"
                    onClick={() => setShowCompare((v) => !v)}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-[#0F172A] bg-white border border-[#CBD5E1] rounded-md hover:bg-[#F1F5F9] transition-colors whitespace-nowrap"
                  >
                    <GitCompare className="w-3.5 h-3.5" aria-hidden="true" />
                    Compare &amp; Update
                  </button>
                )}

                {activeWorkbookName && onFillActiveWorkbook ? (
                  <button
                    type="button"
                    onClick={onFillActiveWorkbook}
                    disabled={isFillingWorkbook || selectedFieldKeys.size === 0}
                    title={`Fill only checked fields into ${activeWorkbookName} (other sheets untouched)`}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-[#106C43] bg-[#ECFDF3] border border-[#BBF7D0] rounded-md hover:bg-[#D1FAE5] transition-colors whitespace-nowrap disabled:opacity-50"
                  >
                    <Download className="w-3.5 h-3.5" aria-hidden="true" />
                    {isFillingWorkbook ? "Filling..." : "Fill Workbook"}
                  </button>
                ) : onOpenWorkbook ? (
                  <button
                    type="button"
                    onClick={onOpenWorkbook}
                    className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-[#475569] bg-white border border-[#E2E6EC] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
                    Link Workbook
                  </button>
                ) : null}

                <button
                  type="button"
                  onClick={onOpenSheet}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-[#475569] bg-white border border-[#E2E6EC] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap"
                >
                  <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
                  Sheet
                </button>

                <button
                  type="button"
                  onClick={() => {
                    onCommitCurrentRow();
                    setJustAdded(true);
                    setTimeout(() => setJustAdded(false), 1800);
                  }}
                  className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] transition-colors whitespace-nowrap"
                >
                  {justAdded ? (
                    <>
                      <Check className="w-3.5 h-3.5" aria-hidden="true" />
                      Added
                    </>
                  ) : (
                    <>
                      <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                      Add Row
                    </>
                  )}
                </button>
              </div>
            </div>
          </div>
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
