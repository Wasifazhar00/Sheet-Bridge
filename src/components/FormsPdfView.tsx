import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  AlertTriangle,
  ArrowLeftRight,
  Check,
  ChevronDown,
  ChevronUp,
  Download,
  FileSpreadsheet,
  FileText,
  FolderDown,
  Lock,
  Pencil,
  Printer,
  RefreshCw,
  RotateCcw,
  SlidersHorizontal,
  Trash2,
  Upload,
  Users,
  Wand2,
  X,
  ZoomIn,
  ZoomOut,
} from "lucide-react";
import type {
  ApplicantRole,
  BatchQueueItem,
  BrainBlockedMapping,
  CustomSynonymEntry,
  ExtractionResult,
  FormPrintConfig,
  JointAccountMode,
  MasterRow,
  SheetTemplate,
  WorkbookProfile,
  WorkbookSheetVisuals,
} from "../types";
import {
  buildPrintableDocumentHtml,
  exportSelectedPagesAsXlsx,
  getPaperDimensionsPx,
  getSuggestedPdfFilename,
  parsePageRange,
  printHtmlViaHiddenFrame,
  renderWorkbookFormsPreview,
  type PrintableApplicantRecord,
  type RenderedFormPage,
} from "../utils/formPdfRenderer";
import {
  ACCOUNT_PACKET_LABELS,
  detectAccountPacketType,
  resolveAccountPacketSheets,
  snapshotTicksToPacketOverride,
  toggleSheetInPacketOverride,
  type AccountCategory,
  type AccountPacketType,
  type PacketOptionalFlags,
  type PacketOverridesByType,
} from "../utils/accountPacketRules";
import {
  buildJointSeparatePackets,
  classifyApplicantIncomeStatus,
  resolveIndividualCustomerName,
} from "../utils/jointExtractor";
import {
  buildPacketFolderName,
  downloadPacketZip,
  sanitizePathSegment,
  type PacketZipFileEntry,
} from "../utils/packetFolderExport";
import { normalizeBankingFieldValue, validateExtractedFields } from "../utils/validation";
import { loadWorkbookBuffer } from "../utils/workbookStorage";
import {
  detectPrimaryFormulaSourceRow,
  downloadExcelBuffer,
  fillWorkbookSurgically,
  getOutputWorkbookFileName,
} from "../utils/workbookSurgicalFill";
import { extractWorkbookVisuals } from "../utils/xlsxStyleReader";

interface FormsPdfViewProps {
  profiles: WorkbookProfile[];
  activeProfile: WorkbookProfile | null;
  currentExtraction: ExtractionResult | null;
  currentPdfName: string | null;
  currentRole: ApplicantRole;
  batchItems: BatchQueueItem[];
  masterRows: MasterRow[];
  activeTemplateId: string;
  activeTemplate?: SheetTemplate;
  onSelectProfile: (id: string) => void;
  onUploadWorkbook: (file: File) => void;
  onDeleteProfile?: (id: string) => void;
  onUpdateProfile?: (next: WorkbookProfile) => void;
  onRecordExportActivity: (summary: string, target: string) => void;
  packetOverrides?: PacketOverridesByType;
  onChangePacketOverrides?: (next: PacketOverridesByType) => void;
  focusRecordRequest?: { id: string; nonce: number } | null;
  onUpdateRecordField?: (recordId: string, fieldKey: string, value: string) => void;
  customSynonyms?: CustomSynonymEntry[];
  jointPacketMode?: JointAccountMode;
  onChangeJointPacketMode?: (mode: JointAccountMode) => void;
  packetType?: AccountPacketType;
  onChangePacketType?: (next: AccountPacketType) => void;
  accountCategory?: AccountCategory;
  onChangeAccountCategory?: (next: AccountCategory) => void;
  packetFlags?: PacketOptionalFlags;
  onChangePacketFlags?: (next: PacketOptionalFlags) => void;
  onDeleteBatchItem?: (batchId: string) => void;
  onDeleteMasterRow?: (rowId: string) => void;
  onClearCurrentPdf?: () => void;
  onClearAllApplicants?: () => void;
  selectedFieldKeys?: Set<string>;
  activeFormSheetNames?: Set<string> | null;
  blockedMappings?: BrainBlockedMapping[];
}

interface ElectronDesktopApi {
  isElectron?: boolean;
  platform?: string;
  exportPdf?: (payload: {
    html: string;
    fileName: string;
    paperSize: "A4" | "Letter" | "Legal";
    landscape: boolean;
    margins: "narrow" | "normal" | "wide";
    preferCSSPageSize?: boolean;
  }) => Promise<{ saved: boolean; filePath?: string; canceled?: boolean; error?: string }>;
  checkExcelAvailable?: () => Promise<{ available: boolean }>;
  previewPdfNativeExcel?: (payload: {
    data: Uint8Array;
    sheetNames: string[];
  }) => Promise<{ ok: boolean; pdfBytes?: Uint8Array | ArrayBuffer; error?: string }>;
  exportPdfNativeExcel?: (payload: {
    data: Uint8Array;
    fileName: string;
    sheetNames: string[];
    autoSaveInExportsDir?: boolean;
  }) => Promise<{ saved: boolean; filePath?: string; canceled?: boolean; error?: string }>;
  exportBatchPdfsNativeExcel?: (payload: {
    jobs: { data: Uint8Array; fileName: string; xlsxFileName: string; sheetNames: string[] }[];
    saveXlsxCopies?: boolean;
  }) => Promise<{ saved: boolean; count?: number; folderPath?: string; canceled?: boolean; error?: string }>;
  exportFullPacketFolder?: (payload: {
    folderName: string;
    useNativeExcel: boolean;
    openFolderAfterExport?: boolean;
    jobs: { data: Uint8Array; xlsxFileName: string; pdfFileName: string; sheetNames: string[] }[];
    htmlJobs?: {
      html: string;
      pdfFileName: string;
      paperSize: "A4" | "Letter" | "Legal";
      landscape: boolean;
      margins: "narrow" | "normal" | "wide";
      preferCSSPageSize?: boolean;
    }[];
  }) => Promise<{ saved: boolean; folderPath?: string; fileCount?: number; engine?: string; canceled?: boolean; error?: string }>;
  openInExcel?: (payload: {
    data: Uint8Array;
    fileName: string;
  }) => Promise<{ opened: boolean; filePath?: string; error?: string }>;
  printHtml?: (payload: {
    html: string;
    landscape?: boolean;
  }) => Promise<{ printed: boolean; canceled?: boolean; error?: string }>;
}

const DEFAULT_CONFIG: FormPrintConfig = {
  paperSize: "A4",
  orientation: "portrait",
  margins: "normal",
  fitToWidth: true,
  showGridlines: true,
  showHeaderFooter: false,
  headerTitle: "",
  autoFillFormSlots: false,
  includeEmptyRows: true,
  pageRange: "",
  useExcelPrintSetup: true,
};

interface PreviewPageFrameProps {
  page: RenderedFormPage;
  config: FormPrintConfig;
  workbookName: string;
  zoom: number;
}

const PreviewPageFrame: React.FC<PreviewPageFrameProps> = React.memo(
  ({ page, config, workbookName, zoom }) => {
    const containerRef = useRef<HTMLDivElement>(null);
    const iframeRef = useRef<HTMLIFrameElement>(null);
    const ps = config.useExcelPrintSetup !== false ? page.printSetup : undefined;
    const effectivePaper = ps?.paperSize || config.paperSize;
    const effectiveOrientation = ps?.orientation || config.orientation;
    const paperDims = useMemo(
      () => getPaperDimensionsPx(effectivePaper, effectiveOrientation),
      [effectivePaper, effectiveOrientation]
    );
    const [contentHeightPx, setContentHeightPx] = useState<number>(
      paperDims.minHeightPx + 32
    );
    const [isNearViewport, setIsNearViewport] = useState<boolean>(
      () => typeof IntersectionObserver === "undefined"
    );

    useEffect(() => {
      const el = containerRef.current;
      if (!el || typeof IntersectionObserver === "undefined") {
        setIsNearViewport(true);
        return;
      }
      const observer = new IntersectionObserver(
        (entries) => {
          for (const entry of entries) {
            if (entry.isIntersecting) {
              setIsNearViewport(true);
            } else {
              setIsNearViewport(false);
            }
          }
        },
        { rootMargin: "600px 0px" }
      );
      observer.observe(el);
      return () => observer.disconnect();
    }, [page.id]);

    const previewHtml = useMemo(() => {
      if (!isNearViewport) return "";
      return buildPrintableDocumentHtml([page], config, workbookName, {
        previewMode: true,
      });
    }, [isNearViewport, page, config, workbookName]);

    const measureHeight = () => {
      try {
        const doc = iframeRef.current?.contentDocument;
        if (!doc) return;
        const bodyH = doc.body?.scrollHeight || 0;
        const docH = doc.documentElement?.scrollHeight || 0;
        const measured = Math.max(paperDims.minHeightPx + 24, bodyH, docH);
        setContentHeightPx(measured);
      } catch {
        setContentHeightPx(paperDims.minHeightPx + 32);
      }
    };

    useEffect(() => {
      setContentHeightPx(paperDims.minHeightPx + 32);
    }, [paperDims.minHeightPx]);

    const scale = zoom / 100;
    const naturalFrameW = paperDims.widthPx + 32;

    return (
      <div
        ref={containerRef}
        className="mx-auto relative"
        style={{
          width: `${Math.round(naturalFrameW * scale)}px`,
          height: `${Math.round(contentHeightPx * scale)}px`,
        }}
      >
        {isNearViewport ? (
          <iframe
            ref={iframeRef}
            title={`Preview page ${page.pageNumber} — ${page.sheetName}`}
            srcDoc={previewHtml}
            sandbox="allow-same-origin"
            onLoad={measureHeight}
            scrolling="no"
            className="border-0 bg-transparent block origin-top-left"
            style={{
              width: `${naturalFrameW}px`,
              height: `${contentHeightPx}px`,
              transform: scale === 1 ? undefined : `scale(${scale})`,
              transformOrigin: "top left",
            }}
          />
        ) : (
          <div
            className="bg-white border border-[#E2E6EC] rounded-sm shadow-sm flex items-center justify-center text-xs text-[#94A3B8] origin-top-left"
            style={{
              width: `${naturalFrameW}px`,
              height: `${contentHeightPx}px`,
              transform: scale === 1 ? undefined : `scale(${scale})`,
              transformOrigin: "top left",
            }}
          >
            Page {page.pageNumber} · {page.sheetName}
          </div>
        )}
      </div>
    );
  }
);

export const FormsPdfView: React.FC<FormsPdfViewProps> = ({
  profiles,
  activeProfile,
  currentExtraction,
  currentPdfName,
  currentRole,
  batchItems,
  masterRows,
  activeTemplateId,
  activeTemplate,
  onSelectProfile,
  onUploadWorkbook,
  onDeleteProfile,
  onUpdateProfile,
  onRecordExportActivity,
  packetOverrides = {},
  onChangePacketOverrides,
  focusRecordRequest = null,
  onUpdateRecordField,
  customSynonyms = [],
  jointPacketMode: controlledJointMode,
  onChangeJointPacketMode,
  packetType: controlledPacketType,
  onChangePacketType,
  accountCategory: controlledAccountCategory,
  onChangeAccountCategory,
  packetFlags: controlledPacketFlags,
  onChangePacketFlags,
  onDeleteBatchItem,
  onDeleteMasterRow,
  onClearCurrentPdf,
  onClearAllApplicants,
  selectedFieldKeys,
  activeFormSheetNames,
  blockedMappings,
}) => {
  const uploadRef = useRef<HTMLInputElement>(null);
  const [workbookBuffer, setWorkbookBuffer] = useState<ArrayBuffer | null>(null);
  const [visualsBySheet, setVisualsBySheet] = useState<Record<string, WorkbookSheetVisuals>>({});
  const [loadError, setLoadError] = useState<string | null>(null);
  const [statusNotice, setStatusNotice] = useState<string | null>(null);
  const [isExporting, setIsExporting] = useState(false);

  const [selectedSheets, setSelectedSheets] = useState<Set<string>>(new Set());
  const [selectedRecordIds, setSelectedRecordIds] = useState<Set<string>>(new Set());
  const [combineJointRecords, setCombineJointRecords] = useState(false);
  const [localJointPacketMode, setLocalJointPacketMode] = useState<JointAccountMode>("single");
  const jointPacketMode = controlledJointMode ?? localJointPacketMode;
  const setJointPacketMode = (m: JointAccountMode) => {
    setLocalJointPacketMode(m);
    onChangeJointPacketMode?.(m);
  };
  const [sharedAccountTitle, setSharedAccountTitle] = useState("");
  const [providerRecordId, setProviderRecordId] = useState<string>("");
  const [targetRowInput, setTargetRowInput] = useState<string>("");
  const [detectedSourceRow, setDetectedSourceRow] = useState<number | null>(null);
  const [excludedPageIds, setExcludedPageIds] = useState<Set<string>>(new Set());
  const [excludedFieldsBySheet, setExcludedFieldsBySheet] = useState<Record<string, Set<string>>>({});
  const [expandedFieldSheet, setExpandedFieldSheet] = useState<string | null>(null);
  const [zoom, setZoom] = useState<number>(100);
  const [isDraggingXlsx, setIsDraggingXlsx] = useState(false);
  const [hasNativeExcel, setHasNativeExcel] = useState(false);
  const [pdfEngine, setPdfEngine] = useState<"builtin" | "excel">("builtin");
  const [previewMode, setPreviewMode] = useState<"html" | "excel">("html");
  const [nativePreviewUrl, setNativePreviewUrl] = useState<string | null>(null);
  const [nativePreviewDirty, setNativePreviewDirty] = useState(false);
  const [isGeneratingNativePreview, setIsGeneratingNativePreview] = useState(false);
  const [lastPdfEngineUsed, setLastPdfEngineUsed] = useState<"excel" | "builtin" | null>(null);
  const nativePreviewUrlRef = useRef<string | null>(null);
  const [config, setConfig] = useState<FormPrintConfig>(DEFAULT_CONFIG);

  // Smart Account-Type Form Packet rules state (enabled by default so Account Type auto-selects matching forms!)
  const [usePacketRules, setUsePacketRules] = useState(true);
  const [localPacketType, setLocalPacketType] = useState<AccountPacketType>("asaan");
  const packetType = controlledPacketType ?? localPacketType;
  const setPacketType = (t: AccountPacketType) => {
    setLocalPacketType(t);
    onChangePacketType?.(t);
  };
  const [localAccountCategory, setLocalAccountCategory] = useState<AccountCategory>("auto");
  const accountCategory = controlledAccountCategory ?? localAccountCategory;
  const setAccountCategory = (c: AccountCategory) => {
    setLocalAccountCategory(c);
    onChangeAccountCategory?.(c);
  };
  const [localPacketFlags, setLocalPacketFlags] = useState<PacketOptionalFlags>({
    signDiffer: false,
    naSignDeclaration: false,
    providerIsBusiness: "auto",
  });
  const packetFlags = controlledPacketFlags ?? localPacketFlags;
  const setPacketFlags = (f: PacketOptionalFlags) => {
    setLocalPacketFlags(f);
    onChangePacketFlags?.(f);
  };
  const [showPacketChecklist, setShowPacketChecklist] = useState(false);
  const [showPacketEditor, setShowPacketEditor] = useState(false);
  const [showQuickEdit, setShowQuickEdit] = useState(false);

  const desktopApi: ElectronDesktopApi | undefined =
    typeof window !== "undefined"
      ? (window as unknown as { sheetBridgeDesktop?: ElectronDesktopApi }).sheetBridgeDesktop
      : undefined;

  useEffect(() => {
    if (!desktopApi?.isElectron || typeof desktopApi.checkExcelAvailable !== "function") return;
    desktopApi
      .checkExcelAvailable()
      .then((res) => {
        const available = Boolean(res?.available);
        setHasNativeExcel(available);
        if (available) setPdfEngine("excel");
      })
      .catch(() => setHasNativeExcel(false));
  }, [desktopApi?.isElectron]);

  const updateNativePreviewUrl = (nextUrl: string | null) => {
    if (nativePreviewUrlRef.current && nativePreviewUrlRef.current !== nextUrl) {
      URL.revokeObjectURL(nativePreviewUrlRef.current);
    }
    nativePreviewUrlRef.current = nextUrl;
    setNativePreviewUrl(nextUrl);
  };

  useEffect(() => {
    return () => {
      if (nativePreviewUrlRef.current) {
        URL.revokeObjectURL(nativePreviewUrlRef.current);
        nativePreviewUrlRef.current = null;
      }
    };
  }, []);

  useEffect(() => {
    updateNativePreviewUrl(null);
    setNativePreviewDirty(false);
    setPreviewMode("html");
  }, [activeProfile?.id, workbookBuffer]);

  useEffect(() => {
    if (nativePreviewUrlRef.current) {
      setNativePreviewDirty(true);
    }
  }, [selectedSheets, selectedRecordIds, excludedPageIds, targetRowInput, currentExtraction, packetType]);

  // Build available applicant records / files list (Current PDF, Batch Queue, Master Sheet rows)
  const availableRecords = useMemo<PrintableApplicantRecord[]>(() => {
    const list: PrintableApplicantRecord[] = [];
    if (currentExtraction && currentPdfName) {
      const custName = resolveIndividualCustomerName(currentExtraction.rowValues, currentPdfName);
      list.push({
        id: "current-pdf",
        label:
          currentExtraction.rowValues.name_as_per_cnic ||
          currentExtraction.rowValues.title_of_account ||
          currentPdfName,
        sourceFile: currentPdfName,
        role: currentRole,
        values: currentExtraction.rowValues,
        accountTitle: currentExtraction.rowValues.title_of_account,
        customerName: custName,
        incomeStatus: classifyApplicantIncomeStatus(currentExtraction.rowValues),
      });
    }
    for (const item of batchItems) {
      if (item.fileName === currentPdfName && item.applicantRole === currentRole && currentExtraction) {
        continue;
      }
      const custName = item.customerName || resolveIndividualCustomerName(item.extractedValues, item.fileName);
      list.push({
        id: `batch-${item.id}`,
        label:
          item.customerName ||
          item.extractedValues.name_as_per_cnic ||
          item.extractedValues.title_of_account ||
          item.fileName,
        sourceFile: item.fileName,
        role: item.applicantRole,
        values: item.extractedValues,
        accountTitle: item.accountTitle || item.extractedValues.title_of_account,
        customerName: custName,
        incomeStatus: item.incomeStatus || classifyApplicantIncomeStatus(item.extractedValues),
      });
    }
    for (const row of masterRows.filter((r) => r.templateId === activeTemplateId).slice(0, 250)) {
      const custName = resolveIndividualCustomerName(row.values, row.sourceFile);
      list.push({
        id: `row-${row.id}`,
        label:
          row.values.name_as_per_cnic ||
          row.values.title_of_account ||
          row.sourceFile,
        sourceFile: row.sourceFile,
        role: row.applicantRole || "Primary Applicant",
        values: row.values,
        accountTitle: row.values.title_of_account,
        customerName: custName,
        incomeStatus: classifyApplicantIncomeStatus(row.values),
      });
    }
    return list;
  }, [currentExtraction, currentPdfName, currentRole, batchItems, masterRows, activeTemplateId]);

  // Load stored workbook buffer + read-only OpenXML visual fidelity whenever active workbook changes
  useEffect(() => {
    let alive = true;
    setWorkbookBuffer(null);
    setVisualsBySheet({});
    setLoadError(null);
    setStatusNotice(null);
    if (!activeProfile) return;

    // Default to Form sheets if any exist; packet sync effect narrows this automatically when Account Packet rules are active
    const formSheets = activeProfile.sheets.filter((s) => s.role === "form").map((s) => s.name);
    const defaultSet = formSheets.length > 0 ? formSheets : activeProfile.sheets.map((s) => s.name);
    setSelectedSheets(new Set(defaultSet));
    setExcludedPageIds(new Set());
    setExcludedFieldsBySheet({});
    setExpandedFieldSheet(null);

    loadWorkbookBuffer(activeProfile.id)
      .then(async (buf) => {
        if (!alive) return;
        if (!buf) {
          setLoadError("Stored workbook buffer not found. Please re-upload your .xlsx workbook.");
          return;
        }
        setWorkbookBuffer(buf);
        try {
          const detected = await detectPrimaryFormulaSourceRow(buf, activeProfile);
          if (alive) setDetectedSourceRow(detected);
        } catch {
          if (alive) setDetectedSourceRow(null);
        }
        try {
          const sheetTargets = activeProfile.sheets
            .filter((s) => Boolean(s.xmlPath))
            .map((s) => ({ name: s.name, xmlPath: s.xmlPath }));
          if (sheetTargets.length > 0) {
            const visuals = await extractWorkbookVisuals(buf, sheetTargets);
            if (alive) setVisualsBySheet(visuals);
          }
        } catch {
          // Non-fatal: fallback gracefully to default styling
        }
      })
      .catch((err) => {
        if (alive) {
          setLoadError(err instanceof Error ? err.message : "Could not read Excel workbook.");
        }
      });

    return () => {
      alive = false;
    };
  }, [activeProfile?.id]);

  // Auto-select the first available record when list changes and nothing valid is selected
  useEffect(() => {
    if (availableRecords.length === 0) return;
    setSelectedRecordIds((prev) => {
      const valid = [...prev].filter((id) => availableRecords.some((r) => r.id === id));
      if (valid.length > 0) return new Set(valid);
      return new Set([availableRecords[0].id]);
    });
  }, [availableRecords]);

  // Honor "Re-open & Print" requests coming from Batch & Log
  useEffect(() => {
    if (!focusRecordRequest) return;
    const match = availableRecords.find((r) => r.id === focusRecordRequest.id);
    if (match) {
      setSelectedRecordIds(new Set([match.id]));
      setStatusNotice(`Loaded "${match.customerName || match.label}" for review & re-printing.`);
    }
  }, [focusRecordRequest?.nonce]);

  const rawSelectedRecords = useMemo(
    () => availableRecords.filter((r) => selectedRecordIds.has(r.id)),
    [availableRecords, selectedRecordIds]
  );

  // Sync shared account title default & provider record when entering joint/dependent mode
  useEffect(() => {
    if (rawSelectedRecords.length >= 2 && jointPacketMode !== "single") {
      if (!sharedAccountTitle.trim()) {
        const pdfTitle = rawSelectedRecords
          .find((r) => (r.accountTitle || r.values.title_of_account || "").trim())
          ?.accountTitle || rawSelectedRecords.find((r) => r.values.title_of_account?.trim())?.values.title_of_account || "";
        if (pdfTitle) setSharedAccountTitle(pdfTitle);
      }
      if (!providerRecordId || !rawSelectedRecords.some((r) => r.id === providerRecordId)) {
        const earner = rawSelectedRecords.find((r) => !r.incomeStatus?.isDependent) || rawSelectedRecords[0];
        setProviderRecordId(earner.id);
      }
    }
  }, [rawSelectedRecords, jointPacketMode, sharedAccountTitle, providerRecordId]);

  const activeRecords = useMemo(() => {
    if (jointPacketMode === "single" || rawSelectedRecords.length < 2) {
      return rawSelectedRecords;
    }
    return buildJointSeparatePackets(rawSelectedRecords, {
      mode: jointPacketMode,
      sharedAccountTitle: sharedAccountTitle.trim() || undefined,
      providerRecordId: providerRecordId || undefined,
    });
  }, [rawSelectedRecords, jointPacketMode, sharedAccountTitle, providerRecordId]);

  const parsedTargetRowOverride = useMemo(() => {
    const n = parseInt(targetRowInput.trim(), 10);
    if (!Number.isFinite(n) || !activeProfile) return undefined;
    return n > activeProfile.headerRow ? n : undefined;
  }, [targetRowInput, activeProfile]);

  const effectiveTargetRow = parsedTargetRowOverride ?? detectedSourceRow ?? undefined;

  const sanityIssues = useMemo(() => {
    if (!activeTemplate || activeRecords.length === 0) return [];
    const collected: { recordLabel: string; fieldLabel: string; message: string; severity: "error" | "warning" }[] = [];
    for (const rec of activeRecords) {
      const pseudoFields = activeTemplate.fields.map((f) => ({
        fieldId: f.id,
        key: f.key,
        label: f.label,
        type: f.type,
        value: (rec.values[f.key] ?? "").trim(),
        source: "manual" as const,
      }));
      const isMinorRec =
        (packetType === "joint-minor-eos" || jointPacketMode === "joint-minor-eos") &&
        Boolean(rec.incomeStatus?.isDependent);
      const issues = validateExtractedFields(pseudoFields, activeTemplate, true, {
        isMinorMode: isMinorRec,
        referenceTitle:
          jointPacketMode !== "single" && sharedAccountTitle.trim()
            ? sharedAccountTitle.trim()
            : undefined,
        applicantRole: rec.role,
      });
      for (const iss of issues) {
        collected.push({
          recordLabel: rec.customerName || rec.label,
          fieldLabel: iss.fieldLabel,
          message: iss.message,
          severity: iss.severity,
        });
      }
    }
    return collected;
  }, [activeTemplate, activeRecords, packetType, jointPacketMode, sharedAccountTitle]);

  const handleSwapJointRoles = () => {
    if (rawSelectedRecords.length < 2) return;
    const other = rawSelectedRecords.find((r) => r.id !== providerRecordId) || rawSelectedRecords[0];
    setProviderRecordId(other.id);
  };

  const resolvedPacket = useMemo(() => {
    if (!activeProfile) return null;
    const providerRec =
      activeRecords.find((r) => !r.incomeStatus?.isDependent) || activeRecords[0];
    return resolveAccountPacketSheets(activeProfile.sheets, activeProfile.masterSheetName, {
      packetType,
      category: accountCategory,
      flags: packetFlags,
      primaryValues: activeRecords[0]?.values || currentExtraction?.rowValues,
      providerValues: providerRec?.values || activeRecords[0]?.values,
      customOverride: packetOverrides[packetType],
    });
  }, [
    activeProfile,
    packetType,
    accountCategory,
    packetFlags,
    activeRecords,
    currentExtraction,
    packetOverrides,
  ]);

  const resolvedPacketSig = useMemo(
    () => (resolvedPacket ? Array.from(resolvedPacket.allSelectedSheets).sort().join("|") : ""),
    [resolvedPacket]
  );

  // Auto-sync selected form sheets whenever active workbook, Account Type, Category, Sign Differ/N/A, or overrides update
  useEffect(() => {
    if (!activeProfile || !usePacketRules || !resolvedPacket) return;
    if (resolvedPacket.allSelectedSheets.size > 0) {
      setSelectedSheets(new Set(resolvedPacket.allSelectedSheets));
    }
  }, [activeProfile?.id, usePacketRules, resolvedPacketSig, resolvedPacket]);

  const applyPacketSelection = (
    nextType: AccountPacketType,
    nextCategory: AccountCategory = accountCategory,
    nextFlags: PacketOptionalFlags = packetFlags,
    overridesArg: PacketOverridesByType = packetOverrides
  ) => {
    if (!activeProfile) return;
    const providerRec =
      activeRecords.find((r) => !r.incomeStatus?.isDependent) || activeRecords[0];
    const resolved = resolveAccountPacketSheets(activeProfile.sheets, activeProfile.masterSheetName, {
      packetType: nextType,
      category: nextCategory,
      flags: nextFlags,
      primaryValues: activeRecords[0]?.values || currentExtraction?.rowValues,
      providerValues: providerRec?.values || activeRecords[0]?.values,
      customOverride: overridesArg[nextType],
    });
    setPacketType(nextType);
    setAccountCategory(nextCategory);
    setPacketFlags(nextFlags);
    setUsePacketRules(true);
    setSelectedSheets(new Set(resolved.allSelectedSheets));
    if (nextType === "joint-minor-eos" && rawSelectedRecords.length >= 2) {
      setJointPacketMode("joint-minor-eos");
      setCombineJointRecords(false);
    }
  };

  const formSheetNames = useMemo(
    () =>
      activeProfile
        ? activeProfile.sheets
            .filter((s) => s.name !== activeProfile.masterSheetName)
            .map((s) => s.name)
        : [],
    [activeProfile]
  );

  const handleToggleSheetInPacket = (sheetName: string, shouldInclude: boolean) => {
    if (!resolvedPacket || !onChangePacketOverrides) return;
    const nextOverrides = toggleSheetInPacketOverride(
      packetOverrides,
      packetType,
      sheetName,
      resolvedPacket.defaultSelectedSheets,
      shouldInclude
    );
    onChangePacketOverrides(nextOverrides);
    applyPacketSelection(packetType, accountCategory, packetFlags, nextOverrides);
  };

  const handleSaveCurrentTicksToPacket = () => {
    if (!resolvedPacket || !onChangePacketOverrides) return;
    const nextOverrides = snapshotTicksToPacketOverride(
      packetOverrides,
      packetType,
      formSheetNames,
      resolvedPacket.defaultSelectedSheets,
      selectedSheets
    );
    onChangePacketOverrides(nextOverrides);
    setUsePacketRules(true);
    setStatusNotice(
      `Saved current sheet selection as custom forms for ${ACCOUNT_PACKET_LABELS[packetType]}.`
    );
  };

  const handleResetPacketOverride = () => {
    if (!onChangePacketOverrides) return;
    const nextOverrides = { ...packetOverrides };
    delete nextOverrides[packetType];
    onChangePacketOverrides(nextOverrides);
    applyPacketSelection(packetType, accountCategory, packetFlags, nextOverrides);
    setStatusNotice(`Reset ${ACCOUNT_PACKET_LABELS[packetType]} back to default forms.`);
  };

  const handleAutoDetectPacket = () => {
    if (!activeProfile) return;
    const isJoint = rawSelectedRecords.length >= 2 || jointPacketMode !== "single";
    const detected = detectAccountPacketType(
      activeRecords[0]?.values || currentExtraction?.rowValues || {},
      isJoint
    );
    applyPacketSelection(detected, "auto", packetFlags);
  };

  // Per-individual sheet routing for Joint Minor / Dependent mode (Provider vs Dependent forms)
  const sheetNamesByRecordId = useMemo<Record<string, string[]> | undefined>(() => {
    if (
      !usePacketRules ||
      packetType !== "joint-minor-eos" ||
      !resolvedPacket ||
      activeRecords.length < 2
    ) {
      return undefined;
    }
    const map: Record<string, string[]> = {};
    for (const rec of activeRecords) {
      const roleList = rec.incomeStatus?.isDependent
        ? resolvedPacket.dependentSheets
        : resolvedPacket.providerSheets;
      const filtered = roleList.filter((name) => selectedSheets.has(name));
      if (filtered.length > 0) map[rec.id] = filtered;
    }
    return Object.keys(map).length > 0 ? map : undefined;
  }, [usePacketRules, packetType, resolvedPacket, activeRecords, selectedSheets]);

  // Compute unfiltered preview pages once so we can inspect EVERY field inside each selected form sheet
  const rawPreviewPages = useMemo(() => {
    if (!activeProfile || !workbookBuffer || selectedSheets.size === 0) return [];
    const orderedNames = activeProfile.sheets
      .map((s) => s.name)
      .filter((name) => selectedSheets.has(name));
    try {
      return renderWorkbookFormsPreview({
        profile: activeProfile,
        sourceBuffer: workbookBuffer,
        selectedSheetNames: orderedNames,
        sheetNamesByRecordId,
        records: activeRecords,
        combineJointRecords,
        config,
        visualsBySheet,
        targetRowOverride: effectiveTargetRow,
      });
    } catch {
      return [];
    }
  }, [activeProfile, workbookBuffer, selectedSheets, sheetNamesByRecordId, activeRecords, combineJointRecords, config, visualsBySheet, effectiveTargetRow]);

  // Extract unique inspectable fields per sheet from the first rendered page of that sheet
  const sheetFieldsMap = useMemo(() => {
    const map = new Map<string, { id: string; label: string; value: string; isFormula: boolean }[]>();
    for (const page of rawPreviewPages) {
      if (map.has(page.sheetName)) continue;
      const items: { id: string; label: string; value: string; isFormula: boolean }[] = [];
      const seen = new Set<string>();
      for (const row of page.rows) {
        for (const cell of row) {
          if (!cell.fieldId || seen.has(cell.fieldId)) continue;
          seen.add(cell.fieldId);
          items.push({
            id: cell.fieldId,
            label: cell.fieldLabel || cell.fieldId,
            value: cell.text,
            isFormula: cell.isFormulaResult,
          });
        }
      }
      map.set(page.sheetName, items);
    }
    return map;
  }, [rawPreviewPages]);

  // Live filtered preview pages respecting one-click per-form, per-field Keep/Skip toggles (transformed in-memory without re-unzipping workbook)
  const allPages = useMemo(() => {
    const hasAnyExcluded = Object.values(excludedFieldsBySheet).some((s) => s.size > 0);
    if (!hasAnyExcluded) return rawPreviewPages;
    return rawPreviewPages.map((page) => {
      const sheetExcluded = excludedFieldsBySheet[page.sheetName];
      if (!sheetExcluded || sheetExcluded.size === 0) return page;
      const preserveAllSheetRows = Boolean(page.printSetup?.printArea) || config.includeEmptyRows;
      let changed = false;
      const nextRows: typeof page.rows = [];
      for (let rIdx = 0; rIdx < page.rows.length; rIdx++) {
        const row = page.rows[rIdx];
        let rowModified = false;
        const mappedRow = row.map((cell) => {
          if (cell.fieldId && sheetExcluded.has(cell.fieldId)) {
            rowModified = true;
            return {
              ...cell,
              text: "",
              isFormulaResult: false,
              isExcluded: true,
            };
          }
          return cell;
        });
        if (rowModified) changed = true;
        if (preserveAllSheetRows || rIdx === 0) {
          nextRows.push(mappedRow);
        } else {
          const rowIdxNum = mappedRow[0]?.row;
          const hasText = mappedRow.some((c) => c.text.trim() !== "");
          const hasBorders = mappedRow.some(
            (rc) =>
              rc.style &&
              (rc.style.borderTop ||
                rc.style.borderRight ||
                rc.style.borderBottom ||
                rc.style.borderLeft ||
                rc.style.fillColor)
          );
          const hasImages =
            rowIdxNum !== undefined && Boolean(page.images?.some((img) => img.fromRow === rowIdxNum));
          if (hasText || hasBorders || hasImages) {
            nextRows.push(mappedRow);
          } else {
            changed = true;
          }
        }
      }
      return changed ? { ...page, rows: nextRows } : page;
    });
  }, [rawPreviewPages, excludedFieldsBySheet, config.includeEmptyRows]);

  const toggleSheetField = (sheetName: string, fieldId: string) => {
    setExcludedFieldsBySheet((prev) => {
      const nextSet = new Set(prev[sheetName] || []);
      if (nextSet.has(fieldId)) nextSet.delete(fieldId);
      else nextSet.add(fieldId);
      return { ...prev, [sheetName]: nextSet };
    });
  };

  const setSheetFieldsMode = (sheetName: string, mode: "all" | "filled" | "none") => {
    const items = sheetFieldsMap.get(sheetName) || [];
    setExcludedFieldsBySheet((prev) => {
      if (mode === "all") return { ...prev, [sheetName]: new Set() };
      if (mode === "none") return { ...prev, [sheetName]: new Set(items.map((i) => i.id)) };
      return {
        ...prev,
        [sheetName]: new Set(items.filter((i) => !i.value.trim()).map((i) => i.id)),
      };
    });
  };

  const allowedByRange = useMemo(
    () => parsePageRange(config.pageRange, allPages.length),
    [config.pageRange, allPages.length]
  );

  const pagesToExport = useMemo(
    () =>
      allPages.filter(
        (p) => allowedByRange.has(p.pageNumber) && !excludedPageIds.has(p.id)
      ),
    [allPages, allowedByRange, excludedPageIds]
  );

  const toggleSheet = (name: string) => {
    setUsePacketRules(false);
    setSelectedSheets((prev) => {
      const next = new Set(prev);
      if (next.has(name)) next.delete(name);
      else next.add(name);
      return next;
    });
  };

  const toggleRecord = (id: string) => {
    setSelectedRecordIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const togglePageInclude = (id: string) => {
    setExcludedPageIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const handlePrintSelected = async () => {
    if (!activeProfile || pagesToExport.length === 0) return;
    setIsExporting(true);
    setLoadError(null);
    setStatusNotice(null);
    try {
      const html = buildPrintableDocumentHtml(pagesToExport, config, activeProfile.fileName);
      const firstPs =
        config.useExcelPrintSetup !== false ? pagesToExport[0]?.printSetup : undefined;
      const isLandscape = (firstPs?.orientation || config.orientation) === "landscape";

      if (desktopApi?.isElectron && typeof desktopApi.printHtml === "function") {
        const res = await desktopApi.printHtml({ html, landscape: isLandscape });
        if (res.canceled) return;
        if (!res.printed && res.error) {
          throw new Error(res.error);
        }
      } else {
        await printHtmlViaHiddenFrame(html);
      }
      onRecordExportActivity(
        `Opened print preview for ${pagesToExport.length} form ${pagesToExport.length === 1 ? "page" : "pages"}`,
        activeProfile.fileName
      );
    } catch (err) {
      setLoadError(err instanceof Error ? err.message : "Could not open print preview.");
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportPdf = async () => {
    if (!activeProfile || pagesToExport.length === 0) return;
    setIsExporting(true);
    setLoadError(null);
    setStatusNotice(null);
    try {
      const html = buildPrintableDocumentHtml(pagesToExport, config, activeProfile.fileName);
      const suggestedName = getSuggestedPdfFilename(
        activeProfile.fileName,
        combineJointRecords && activeRecords.length > 1
          ? `Joint_${activeRecords.length}_Holders`
          : activeRecords[0]?.label
      );

      // Native Electron desktop silent vector PDF save (preserves Urdu RTL cleanly!)
      if (desktopApi?.isElectron && typeof desktopApi.exportPdf === "function") {
        const firstPs =
          config.useExcelPrintSetup !== false ? pagesToExport[0]?.printSetup : undefined;
        const res = await desktopApi.exportPdf({
          html,
          fileName: suggestedName,
          paperSize: firstPs?.paperSize || config.paperSize,
          landscape: (firstPs?.orientation || config.orientation) === "landscape",
          margins: config.margins,
          preferCSSPageSize: config.useExcelPrintSetup !== false,
        });
        if (res.canceled) return;
        if (!res.saved) {
          throw new Error(res.error || "Could not export PDF file.");
        }
        setLastPdfEngineUsed("builtin");
        setStatusNotice(`Saved vector PDF (${pagesToExport.length} pages): ${res.filePath || suggestedName}`);
        onRecordExportActivity(
          `Exported ${pagesToExport.length}-page vector PDF from "${activeProfile.fileName}"`,
          suggestedName
        );
        return;
      }

      // Web browser / preview fallback: hidden iframe native Save-as-PDF dialog (no popup blocked)
      await printHtmlViaHiddenFrame(html);
      setLastPdfEngineUsed("builtin");
      setStatusNotice(
        `Prepared ${pagesToExport.length} ${pagesToExport.length === 1 ? "page" : "pages"} — select "Save as PDF" in the print dialog.`
      );
      onRecordExportActivity(
        `Prepared ${pagesToExport.length}-page PDF print output for "${activeProfile.fileName}"`,
        suggestedName
      );
    } catch (err) {
      setLoadError(err instanceof Error ? err.message : "PDF export failed.");
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportSelectedXlsx = async () => {
    if (!activeProfile || !workbookBuffer) return;
    setIsExporting(true);
    setLoadError(null);
    setStatusNotice(null);
    try {
      const targetRec = activeRecords[0];
      const outName = getOutputWorkbookFileName(activeProfile.fileName);
      if (targetRec) {
        const filled = await buildFilledCopyForNativeExcel(targetRec);
        downloadExcelBuffer(filled.buffer, outName);
        setStatusNotice(
          `Exported exact native workbook "${outName}" — all form sheets, Print_Areas, page breaks, columns, rows, fonts & logos preserved untouched.`
        );
        onRecordExportActivity(
          `Exported exact native .xlsx copy "${outName}"`,
          outName
        );
      } else {
        exportSelectedPagesAsXlsx(pagesToExport, outName);
        setStatusNotice(`Exported "${outName}".`);
        onRecordExportActivity(`Exported "${outName}"`, outName);
      }
    } catch (err) {
      setLoadError(err instanceof Error ? err.message : "Could not export Excel workbook.");
    } finally {
      setIsExporting(false);
    }
  };

  const buildFilledCopyForNativeExcel = async (
    targetRec = activeRecords[0]
  ): Promise<{ buffer: ArrayBuffer; sheetNames: string[] }> => {
    if (!activeProfile || !workbookBuffer) {
      throw new Error("Please load an Excel workbook first.");
    }
    const sheetNames = Array.from(new Set(pagesToExport.map((p) => p.sheetName)));
    if (!targetRec) {
      return { buffer: workbookBuffer, sheetNames };
    }
    const packetSheets =
      activeFormSheetNames ??
      (resolvedPacket?.allSelectedSheets?.size ? resolvedPacket.allSelectedSheets : selectedSheets);
    const filled = await fillWorkbookSurgically({
      profile: { ...activeProfile, formSheetsReadOnly: true, updateFormDirectSlots: false },
      sourceBuffer: workbookBuffer,
      extractedValues: targetRec.values,
      selectedFieldKeys,
      mode: effectiveTargetRow ? "update" : "auto",
      targetRowOverride: effectiveTargetRow,
      allowFormSheetWrites: false,
      template: activeTemplate,
      customSynonyms,
      enableLabelValueCells: true,
      packetType,
      activeFormSheetNames: packetSheets,
      blockedMappings,
    });
    return { buffer: filled.buffer, sheetNames };
  };

  const handleExportPdfViaExcel = async () => {
    if (!activeProfile || !workbookBuffer || pagesToExport.length === 0) return;
    if (!desktopApi?.exportPdfNativeExcel) return;
    setIsExporting(true);
    setLoadError(null);
    setStatusNotice("Preparing filled copy and exporting via Microsoft Excel...");
    try {
      const { buffer, sheetNames } = await buildFilledCopyForNativeExcel(activeRecords[0]);
      const suggestedName = getSuggestedPdfFilename(
        activeProfile.fileName,
        activeRecords[0]?.customerName || activeRecords[0]?.label
      );
      const res = await desktopApi.exportPdfNativeExcel({
        data: new Uint8Array(buffer),
        fileName: suggestedName,
        sheetNames,
      });
      if (res.canceled) {
        setStatusNotice(null);
        return;
      }
      if (!res.saved) {
        throw new Error(res.error || "Microsoft Excel could not generate PDF.");
      }
      setLastPdfEngineUsed("excel");
      setStatusNotice(`Saved native Excel PDF: ${res.filePath || suggestedName}`);
      onRecordExportActivity(
        `Exported native Excel PDF (${sheetNames.length} sheets) from "${activeProfile.fileName}"`,
        suggestedName
      );
    } catch (err) {
      setLoadError(err instanceof Error ? err.message : "Native Excel PDF export failed.");
      setStatusNotice(null);
    } finally {
      setIsExporting(false);
    }
  };

  const handleGenerateNativePreview = async () => {
    if (!activeProfile || !workbookBuffer || pagesToExport.length === 0) return;
    if (!desktopApi?.previewPdfNativeExcel) return;
    setIsGeneratingNativePreview(true);
    setLoadError(null);
    setStatusNotice("Rendering exact Microsoft Excel print preview...");
    try {
      const { buffer, sheetNames } = await buildFilledCopyForNativeExcel(activeRecords[0]);
      const res = await desktopApi.previewPdfNativeExcel({
        data: new Uint8Array(buffer),
        sheetNames,
      });
      if (!res.ok || !res.pdfBytes) {
        throw new Error(res.error || "Microsoft Excel could not render print preview.");
      }
      const bytes =
        res.pdfBytes instanceof Uint8Array
          ? res.pdfBytes
          : new Uint8Array(res.pdfBytes);
      const copyBuffer = new ArrayBuffer(bytes.byteLength);
      new Uint8Array(copyBuffer).set(bytes);
      const blobUrl = URL.createObjectURL(new Blob([copyBuffer], { type: "application/pdf" }));
      updateNativePreviewUrl(blobUrl);
      setNativePreviewDirty(false);
      setPreviewMode("excel");
      setStatusNotice(
        `Excel native print preview ready (${sheetNames.length} ${sheetNames.length === 1 ? "sheet" : "sheets"}).`
      );
    } catch (err) {
      setLoadError(
        err instanceof Error ? err.message : "Could not render Microsoft Excel print preview."
      );
      setStatusNotice(null);
    } finally {
      setIsGeneratingNativePreview(false);
    }
  };

  const handleBatchExportPdfViaExcel = async () => {
    if (!activeProfile || !workbookBuffer || activeRecords.length < 2 || pagesToExport.length === 0) return;
    if (!desktopApi?.exportBatchPdfsNativeExcel) return;
    setIsExporting(true);
    setLoadError(null);
    setStatusNotice(`Preparing ${activeRecords.length} separate form packets for Microsoft Excel...`);
    try {
      const jobs: { data: Uint8Array; fileName: string; xlsxFileName: string; sheetNames: string[] }[] = [];
      for (let i = 0; i < activeRecords.length; i++) {
        const rec = activeRecords[i];
        const { buffer, sheetNames: defaultSheetNames } = await buildFilledCopyForNativeExcel(rec);
        const recSheetNames =
          sheetNamesByRecordId?.[rec.id]?.length ? sheetNamesByRecordId[rec.id] : defaultSheetNames;
        const tag = (rec.customerName || rec.label || `Packet_${i + 1}`)
          .replace(/[^a-zA-Z0-9\s_-]/g, "")
          .trim()
          .replace(/\s+/g, "_")
          .slice(0, 36);
        const roleTag = rec.incomeStatus?.isDependent ? "Dependent" : rec.jointAccountMode && rec.jointAccountMode !== "single" ? "Provider" : `Holder${i + 1}`;
        const pdfName = getSuggestedPdfFilename(activeProfile.fileName, `${tag}_${roleTag}`);
        const xlsxName = pdfName.replace(/\.pdf$/i, ".xlsx");
        jobs.push({
          data: new Uint8Array(buffer),
          fileName: pdfName,
          xlsxFileName: xlsxName,
          sheetNames: recSheetNames,
        });
      }
      const res = await desktopApi.exportBatchPdfsNativeExcel({
        jobs,
        saveXlsxCopies: true,
      });
      if (res.canceled) {
        setStatusNotice(null);
        return;
      }
      if (!res.saved) {
        throw new Error(res.error || "Batch Excel PDF export failed.");
      }
      setLastPdfEngineUsed("excel");
      setStatusNotice(
        `Exported ${res.count || jobs.length} separate PDF & .xlsx packets to: ${res.folderPath || "exports folder"}`
      );
      onRecordExportActivity(
        `Batch exported ${res.count || jobs.length} separate native Excel PDFs from "${activeProfile.fileName}"`,
        res.folderPath || activeProfile.fileName
      );
    } catch (err) {
      setLoadError(err instanceof Error ? err.message : "Batch native Excel PDF export failed.");
      setStatusNotice(null);
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportFullPacketFolder = async () => {
    if (!activeProfile || !workbookBuffer || pagesToExport.length === 0) return;
    setIsExporting(true);
    setLoadError(null);
    setStatusNotice("Building organized Full Packet folder...");
    try {
      const primary = activeRecords[0];
      const accountNo =
        primary?.values?.account_number ||
        activeRecords.find((r) => r.values?.account_number?.trim())?.values.account_number ||
        "";
      const displayName =
        jointPacketMode !== "single" && sharedAccountTitle.trim()
          ? sharedAccountTitle.trim()
          : primary?.customerName || primary?.values?.title_of_account || primary?.label || "";
      const folderName = buildPacketFolderName(accountNo, displayName, activeProfile.fileName);
      const defaultSheetNames = Array.from(new Set(pagesToExport.map((p) => p.sheetName)));
      const targets = activeRecords.length > 0 ? activeRecords : [];

      const excelJobs: {
        data: Uint8Array;
        xlsxFileName: string;
        pdfFileName: string;
        sheetNames: string[];
      }[] = [];

      if (targets.length === 0) {
        const base = sanitizePathSegment(activeProfile.fileName.replace(/\.xlsx$/i, ""), 48);
        excelJobs.push({
          data: new Uint8Array(workbookBuffer),
          xlsxFileName: `${base}_Filled.xlsx`,
          pdfFileName: `${base}_Forms.pdf`,
          sheetNames: defaultSheetNames,
        });
      } else {
        for (let i = 0; i < targets.length; i++) {
          const rec = targets[i];
          const { buffer } = await buildFilledCopyForNativeExcel(rec);
          const recSheetNames = sheetNamesByRecordId?.[rec.id]?.length
            ? sheetNamesByRecordId[rec.id]
            : defaultSheetNames;
          const personTag = sanitizePathSegment(rec.customerName || rec.label || `Applicant_${i + 1}`, 38);
          const roleTag =
            targets.length > 1
              ? rec.incomeStatus?.isDependent
                ? "_Dependent"
                : jointPacketMode !== "single"
                ? "_Provider"
                : `_Holder${i + 1}`
              : "";
          const baseName = `${personTag}${roleTag}`;
          excelJobs.push({
            data: new Uint8Array(buffer),
            xlsxFileName: `${baseName}.xlsx`,
            pdfFileName: `${baseName}_Forms.pdf`,
            sheetNames: recSheetNames,
          });
        }
      }

      // Desktop Electron: save named subfolder with filled .xlsx + native Excel PDF (or vector PDF fallback)
      if (desktopApi?.isElectron && typeof desktopApi.exportFullPacketFolder === "function") {
        const useNativeForPacket = pdfEngine === "excel";
        const htmlJobs = !useNativeForPacket
          ? excelJobs.map((job, idx) => {
              const rec = targets[idx];
              const recPages = rec
                ? pagesToExport.filter((p) => p.recordId === rec.id || targets.length === 1)
                : pagesToExport;
              const usePages = recPages.length > 0 ? recPages : pagesToExport;
              return {
                html: buildPrintableDocumentHtml(usePages, config, activeProfile.fileName),
                pdfFileName: job.pdfFileName,
                paperSize: config.paperSize,
                landscape: config.orientation === "landscape",
                margins: config.margins,
                preferCSSPageSize: config.useExcelPrintSetup !== false,
              };
            })
          : undefined;

        const res = await desktopApi.exportFullPacketFolder({
          folderName,
          useNativeExcel: useNativeForPacket,
          openFolderAfterExport: true,
          jobs: excelJobs,
          htmlJobs,
        });
        if (res.canceled) {
          setStatusNotice(null);
          return;
        }
        if (!res.saved) {
          throw new Error(res.error || "Full packet folder export failed.");
        }
        setLastPdfEngineUsed(res.engine === "excel" ? "excel" : "builtin");
        setStatusNotice(
          `Saved Full Packet (${res.fileCount || excelJobs.length} files${
            res.engine === "excel" ? ", native Excel PDFs" : res.engine === "vector" ? ", vector PDFs" : ""
          }) in: ${res.folderPath || folderName}`
        );
        onRecordExportActivity(
          `Exported Full Packet folder "${folderName}" (${res.fileCount || excelJobs.length} files)`,
          res.folderPath || folderName
        );
        return;
      }

      // Web / PWA fallback: download organized .zip containing <folderName>/ with filled .xlsx + print HTML
      const zipEntries: PacketZipFileEntry[] = [];
      for (const job of excelJobs) {
        zipEntries.push({ fileName: job.xlsxFileName, data: job.data });
      }
      const printHtml = buildPrintableDocumentHtml(pagesToExport, config, activeProfile.fileName);
      zipEntries.push({
        fileName: `${folderName}_Print_Forms.html`,
        data: printHtml,
      });
      const zipRes = await downloadPacketZip(folderName, zipEntries);
      setStatusNotice(
        `Downloaded organized packet "${zipRes.fileName}" (${zipRes.count} files in folder "${folderName}/").`
      );
      onRecordExportActivity(
        `Exported Full Packet ZIP "${zipRes.fileName}" (${zipRes.count} files)`,
        zipRes.fileName
      );
    } catch (err) {
      setLoadError(err instanceof Error ? err.message : "Full packet export failed.");
      setStatusNotice(null);
    } finally {
      setIsExporting(false);
    }
  };

  const handleOpenInExcel = async () => {
    if (!activeProfile || !workbookBuffer || !desktopApi?.openInExcel) return;
    setIsExporting(true);
    setLoadError(null);
    setStatusNotice(null);
    try {
      const { buffer } = await buildFilledCopyForNativeExcel();
      const outName = getOutputWorkbookFileName(activeProfile.fileName);
      const res = await desktopApi.openInExcel({
        data: new Uint8Array(buffer),
        fileName: outName,
      });
      if (!res.opened) {
        throw new Error(res.error || "Could not open file in Microsoft Excel.");
      }
      setStatusNotice(`Opened filled copy in Excel (master file untouched): ${res.filePath || outName}`);
      onRecordExportActivity(`Opened filled copy "${outName}" in Microsoft Excel`, outName);
    } catch (err) {
      setLoadError(err instanceof Error ? err.message : "Could not open Excel.");
    } finally {
      setIsExporting(false);
    }
  };

  const handleDropXlsx = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDraggingXlsx(false);
    const file = e.dataTransfer.files?.[0];
    if (file && file.name.toLowerCase().endsWith(".xlsx")) {
      onUploadWorkbook(file);
    }
  };

  return (
    <div
      className={`space-y-4 rounded-lg transition-colors ${isDraggingXlsx ? "ring-2 ring-[#106C43] ring-offset-2" : ""}`}
      onDragOver={(e) => {
        e.preventDefault();
        setIsDraggingXlsx(true);
      }}
      onDragLeave={(e) => {
        if (e.currentTarget === e.target) setIsDraggingXlsx(false);
      }}
      onDrop={handleDropXlsx}
    >
      {/* Top Action Header */}
      <div className="bg-white border border-[#E2E6EC] rounded-lg px-5 py-3.5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3 min-w-0">
          <div className="w-9 h-9 rounded-md bg-[#ECFDF3] text-[#106C43] flex items-center justify-center shrink-0">
            <Printer className="w-4.5 h-4.5" aria-hidden="true" />
          </div>
          <div className="min-w-0">
            <h2 className="text-sm font-semibold text-[#0F172A]">
              Export &amp; Print Excel Forms to PDF
            </h2>
            <p className="text-xs text-[#64748B] truncate">
              Choose sheets, applicant records (single or joint), page range &amp; preview before printing or saving PDF
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <input
            ref={uploadRef}
            type="file"
            accept=".xlsx"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) {
                onUploadWorkbook(f);
                e.target.value = "";
              }
            }}
          />
          {profiles.length > 0 && (
            <div className="inline-flex items-center gap-1.5">
              <select
                value={activeProfile?.id || ""}
                onChange={(e) => onSelectProfile(e.target.value)}
                aria-label="Select workbook"
                className="px-2.5 py-1.5 text-xs font-medium text-[#0F172A] bg-white border border-[#D4DAE3] rounded-md max-w-[200px]"
              >
                {profiles.map((p) => (
                  <option key={p.id} value={p.id}>
                    {p.fileName}
                  </option>
                ))}
              </select>
              {activeProfile && onDeleteProfile && (
                <button
                  type="button"
                  onClick={() => onDeleteProfile(activeProfile.id)}
                  title={`Delete saved workbook "${activeProfile.fileName}"`}
                  aria-label="Delete saved workbook"
                  className="p-1.5 text-[#94A3B8] hover:text-[#DC2626] hover:bg-[#FEF2F2] border border-[#D4DAE3] hover:border-[#FECACA] rounded-md transition-colors"
                >
                  <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
              )}
            </div>
          )}
          <button
            type="button"
            onClick={handleExportSelectedXlsx}
            disabled={!workbookBuffer || isExporting}
            title="Downloads a surgically filled copy of the ORIGINAL .xlsx — zero changes to any form sheet, column, row, Print_Area, page break, font, border, or logo"
            className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] disabled:opacity-45 whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
            Export .xlsx
          </button>
          <span className="h-5 w-px bg-[#E2E6EC] hidden sm:inline-block" aria-hidden="true" />
          <button
            type="button"
            onClick={handlePrintSelected}
            disabled={pagesToExport.length === 0 || isExporting}
            className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-[#0F172A] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] disabled:opacity-45 whitespace-nowrap"
          >
            <Printer className="w-3.5 h-3.5" aria-hidden="true" />
            Print ({pagesToExport.length})
          </button>
          <span className="h-5 w-px bg-[#E2E6EC] hidden sm:inline-block" aria-hidden="true" />
          {desktopApi?.isElectron && (
            <>
              <button
                type="button"
                onClick={handleOpenInExcel}
                disabled={!workbookBuffer || isExporting}
                title="Open a filled copy in Microsoft Excel (keeps master file untouched)"
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-[#0F172A] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] disabled:opacity-45 whitespace-nowrap"
              >
                <FileSpreadsheet className="w-3.5 h-3.5 text-[#106C43]" aria-hidden="true" />
                Open in Excel
              </button>
              {activeRecords.length >= 2 && typeof desktopApi.exportBatchPdfsNativeExcel === "function" && (
                <button
                  type="button"
                  onClick={handleBatchExportPdfViaExcel}
                  disabled={pagesToExport.length === 0 || isExporting}
                  title="Export each selected holder/packet as its own separate .xlsx + native Excel PDF"
                  className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-[#106C43] bg-[#F2FBF6] border border-[#BBF7D0] rounded-md hover:bg-[#DCFCE7] disabled:opacity-45 whitespace-nowrap"
                >
                  <Users className="w-3.5 h-3.5" aria-hidden="true" />
                  Batch ({activeRecords.length})
                </button>
              )}
            </>
          )}
          <button
            type="button"
            onClick={handleExportFullPacketFolder}
            disabled={pagesToExport.length === 0 || isExporting || !workbookBuffer}
            title="Export organized subfolder (AccountNo - Name) with filled .xlsx and PDFs together (downloads .zip in browser)"
            className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-[#106C43] bg-[#F2FBF6] border border-[#BBF7D0] rounded-md hover:bg-[#DCFCE7] disabled:opacity-45 whitespace-nowrap"
          >
            <FolderDown className="w-3.5 h-3.5" aria-hidden="true" />
            Full Packet
          </button>
          <button
            type="button"
            onClick={
              pdfEngine === "excel" && desktopApi?.isElectron
                ? handleExportPdfViaExcel
                : handleExportPdf
            }
            disabled={pagesToExport.length === 0 || isExporting}
            title={
              pdfEngine === "excel" && desktopApi?.isElectron
                ? "Runs Microsoft Excel silently in the background to export exact native Print Area PDFs"
                : "Exports the exact same layout shown in Live Preview and Print"
            }
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-medium rounded-md text-white bg-[#106C43] hover:bg-[#0D5A37] disabled:opacity-45 whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" aria-hidden="true" />
            {isExporting
              ? "Preparing..."
              : pdfEngine === "excel" && desktopApi?.isElectron
              ? `Export PDF via Excel (${pagesToExport.length})`
              : `Export PDF (${pagesToExport.length})`}
          </button>
        </div>
      </div>

      {loadError && (
        <div className="px-4 py-2.5 text-xs text-[#991B1B] bg-[#FEF2F2] border border-[#FECACA] rounded-md flex items-center justify-between gap-2">
          <span>{loadError}</span>
          <button
            type="button"
            onClick={() => setLoadError(null)}
            aria-label="Dismiss error"
            className="p-0.5 text-[#991B1B] hover:bg-[#FEE2E2] rounded shrink-0"
          >
            <X className="w-3.5 h-3.5" aria-hidden="true" />
          </button>
        </div>
      )}

      {statusNotice && (
        <div className="px-4 py-2.5 text-xs text-[#14532D] bg-[#F0FDF4] border border-[#BBF7D0] rounded-md flex items-center justify-between gap-2">
          <div className="flex items-center gap-2 min-w-0">
            <Check className="w-4 h-4 shrink-0" aria-hidden="true" />
            <span className="truncate" title={statusNotice}>{statusNotice}</span>
          </div>
          <button
            type="button"
            onClick={() => setStatusNotice(null)}
            aria-label="Dismiss notice"
            className="p-0.5 text-[#14532D] hover:bg-[#DCFCE7] rounded shrink-0"
          >
            <X className="w-3.5 h-3.5" aria-hidden="true" />
          </button>
        </div>
      )}

      {!activeProfile ? (
        <div className="bg-white border border-[#E2E6EC] rounded-lg px-8 py-14 text-center">
          <div className="w-12 h-12 mx-auto rounded-md bg-[#F1F5F9] text-[#475569] flex items-center justify-center">
            <FileSpreadsheet className="w-6 h-6" aria-hidden="true" />
          </div>
          <h3 className="mt-4 text-base font-semibold text-[#0F172A]">
            Load an Excel workbook to export its forms as PDF
          </h3>
          <p className="mt-1.5 text-xs text-[#64748B] max-w-md mx-auto">
            Upload or drag &amp; drop your multi-sheet `.xlsx` file (Master Data + Form sheets). SheetBridge keeps every form sheet read-only, uses your exact Excel print style (paper size, orientation, margins, and print area), and generates clean PDFs.
          </p>
          <div className="mt-5 flex flex-wrap items-center justify-center gap-2.5">
            <button
              type="button"
              onClick={() => uploadRef.current?.click()}
              className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37]"
            >
              <Upload className="w-3.5 h-3.5" aria-hidden="true" />
              Upload .xlsx workbook
            </button>
          </div>
        </div>
      ) : (
        <div className="grid grid-cols-1 xl:grid-cols-12 gap-5 items-start">
          {/* Left Configuration Column */}
          <div className="xl:col-span-4 space-y-4">
            {/* 1. Select Sheets / Forms */}
            <div className="bg-white border border-[#E2E6EC] rounded-lg overflow-hidden">
              <div className="px-4 py-2.5 border-b border-[#ECEFF4] bg-[#FAFBFD] flex items-center justify-between gap-2">
                <h3 className="text-xs font-semibold text-[#0F172A]">
                  1. Sheets / Forms ({selectedSheets.size}/{activeProfile.sheets.length})
                </h3>
                <div className="flex items-center gap-2 text-[11px]">
                  <button
                    type="button"
                    onClick={() => {
                      setUsePacketRules(false);
                      setSelectedSheets(
                        new Set(activeProfile.sheets.filter((s) => s.role === "form").map((s) => s.name))
                      );
                    }}
                    className="text-[#106C43] font-medium hover:underline"
                  >
                    Forms
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setUsePacketRules(false);
                      setSelectedSheets(new Set(activeProfile.sheets.map((s) => s.name)));
                    }}
                    className="text-[#334155] hover:underline"
                  >
                    All
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setUsePacketRules(false);
                      setSelectedSheets(new Set());
                    }}
                    className="text-[#64748B] hover:underline"
                  >
                    None
                  </button>
                </div>
              </div>
              {/* Smart Account-Type Form Packet Selector */}
              <div className="px-4 py-3 border-b border-[#ECEFF4] bg-[#F8FAFC] space-y-2">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-[11px] font-semibold text-[#0F172A]">
                    Account Packet Preset
                  </span>
                  <button
                    type="button"
                    onClick={handleAutoDetectPacket}
                    className="text-[10px] font-semibold text-[#106C43] hover:underline"
                    title="Auto-detect account type and Current/Saving KFS from extracted PDF fields"
                  >
                    Auto-detect
                  </button>
                </div>

                <div className="grid grid-cols-2 gap-1.5" role="radiogroup" aria-label="Account packet type">
                  {([
                    ["asaan", "Asaan Account"],
                    ["business", "Business / Self-Emp"],
                    ["salaried", "Salaried / Govt"],
                    ["remittance", "Home Remittance"],
                    ["joint-minor-eos", "Joint Minor (E/S)"],
                  ] as const).map(([key, label]) => {
                    const active = usePacketRules && packetType === key;
                    const ov = packetOverrides[key];
                    const addCount = ov?.includeSheets?.length || 0;
                    const remCount = ov?.excludeSheets?.length || 0;
                    const hasCustom = addCount > 0 || remCount > 0;
                    return (
                      <button
                        key={key}
                        type="button"
                        role="radio"
                        aria-checked={active}
                        onClick={() => applyPacketSelection(key)}
                        className={`px-2 py-1.5 text-[10px] font-medium rounded border transition-colors text-left flex items-center gap-1.5 ${
                          active
                            ? "bg-[#106C43] text-white border-[#106C43]"
                            : "bg-white text-[#334155] border-[#D4DAE3] hover:border-[#106C43]/60"
                        }`}
                      >
                        <span
                          className={`w-3 h-3 rounded-full border shrink-0 flex items-center justify-center ${
                            active ? "border-white bg-white/15" : "border-[#94A3B8]"
                          }`}
                          aria-hidden="true"
                        >
                          {active && <span className="w-1.5 h-1.5 rounded-full bg-white" />}
                        </span>
                        <span className="truncate flex-1">{label}</span>
                        {hasCustom && (
                          <span
                            className={`text-[9px] font-semibold shrink-0 ${
                              active ? "text-[#DCFCE7]" : "text-[#106C43]"
                            }`}
                            title={`Custom forms: ${addCount} added, ${remCount} excluded`}
                          >
                            {addCount > 0 ? `+${addCount}` : ""}
                            {remCount > 0 ? `−${remCount}` : ""}
                          </span>
                        )}
                      </button>
                    );
                  })}
                </div>

                <div className="flex flex-wrap items-center justify-between gap-2 text-[10px]">
                  <div className="flex items-center gap-1">
                    <span className="text-[#64748B]">KFS:</span>
                    {(["auto", "current", "saving"] as const).map((cat) => (
                      <button
                        key={cat}
                        type="button"
                        onClick={() => applyPacketSelection(packetType, cat, packetFlags)}
                        className={`px-1.5 py-0.5 rounded font-medium ${
                          accountCategory === cat
                            ? "bg-[#DCFCE7] text-[#14532D]"
                            : "text-[#475569] hover:bg-white"
                        }`}
                      >
                        {cat === "auto"
                          ? `Auto (${resolvedPacket?.effectiveCategory === "saving" ? "Sav" : "Cur"})`
                          : cat === "current"
                          ? "Current"
                          : "Saving"}
                      </button>
                    ))}
                  </div>
                  {packetType === "joint-minor-eos" && (
                    <div className="flex items-center gap-1">
                      <span className="text-[#64748B]">Provider:</span>
                      {([
                        ["auto", "Auto"],
                        ["yes", "Business"],
                        ["no", "Salaried"],
                      ] as const).map(([val, lbl]) => (
                        <button
                          key={val}
                          type="button"
                          onClick={() =>
                            applyPacketSelection(packetType, accountCategory, {
                              ...packetFlags,
                              providerIsBusiness: val,
                            })
                          }
                          className={`px-1.5 py-0.5 rounded font-medium ${
                            packetFlags.providerIsBusiness === val
                              ? "bg-[#DCFCE7] text-[#14532D]"
                              : "text-[#475569] hover:bg-white"
                          }`}
                        >
                          {lbl}
                        </button>
                      ))}
                    </div>
                  )}
                </div>

                <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-[10px] text-[#334155]">
                  <label className="inline-flex items-center gap-1.5 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={packetFlags.signDiffer}
                      onChange={(e) =>
                        applyPacketSelection(packetType, accountCategory, {
                          ...packetFlags,
                          signDiffer: e.target.checked,
                        })
                      }
                      className="w-3 h-3 accent-[#106C43]"
                    />
                    <span>Sign Differ</span>
                  </label>
                  <label className="inline-flex items-center gap-1.5 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={packetFlags.naSignDeclaration}
                      onChange={(e) =>
                        applyPacketSelection(packetType, accountCategory, {
                          ...packetFlags,
                          naSignDeclaration: e.target.checked,
                        })
                      }
                      className="w-3 h-3 accent-[#106C43]"
                    />
                    <span>N/A Sign Decl.</span>
                  </label>
                  {usePacketRules && resolvedPacket && (
                    <div className="ml-auto flex items-center gap-2">
                      <button
                        type="button"
                        onClick={() => setShowPacketEditor((v) => !v)}
                        className="inline-flex items-center gap-0.5 text-[#334155] font-medium hover:text-[#106C43]"
                        title="Include or exclude specific Excel forms for this account type"
                      >
                        <SlidersHorizontal className="w-3 h-3" aria-hidden="true" />
                        {showPacketEditor ? "Done" : "Edit forms"}
                      </button>
                      <button
                        type="button"
                        onClick={() => setShowPacketChecklist((v) => !v)}
                        className="inline-flex items-center gap-0.5 text-[#106C43] font-medium hover:underline"
                      >
                        {resolvedPacket.checklist.filter((c) => c.found).length}/{resolvedPacket.checklist.length} matched
                        {showPacketChecklist ? (
                          <ChevronUp className="w-3 h-3" aria-hidden="true" />
                        ) : (
                          <ChevronDown className="w-3 h-3" aria-hidden="true" />
                        )}
                      </button>
                    </div>
                  )}
                </div>

                {usePacketRules && showPacketEditor && resolvedPacket && (
                  <div className="pt-2 border-t border-[#E2E6EC] space-y-1.5 text-[10px]">
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <span className="font-semibold text-[#0F172A]">
                        Include / Exclude for {ACCOUNT_PACKET_LABELS[packetType]}
                      </span>
                      <div className="flex items-center gap-2">
                        <button
                          type="button"
                          onClick={handleSaveCurrentTicksToPacket}
                          className="text-[#106C43] font-medium hover:underline"
                          title="Save the checked sheets below as this account type's custom form list"
                        >
                          Save current ticks
                        </button>
                        {packetOverrides[packetType] && (
                          <button
                            type="button"
                            onClick={handleResetPacketOverride}
                            className="inline-flex items-center gap-0.5 text-[#92400E] font-medium hover:underline"
                            title="Remove custom include/exclude overrides for this account type"
                          >
                            <RotateCcw className="w-2.5 h-2.5" aria-hidden="true" />
                            Reset type
                          </button>
                        )}
                      </div>
                    </div>
                    <p className="text-[#64748B] leading-snug">
                      Saved automatically in portable storage for future packets of this type.
                    </p>
                    <div className="max-h-44 overflow-y-auto divide-y divide-[#EEF2F6] bg-white border border-[#E2E6EC] rounded">
                      {formSheetNames.length === 0 ? (
                        <div className="px-2.5 py-2 text-[#64748B]">No form sheets found in workbook.</div>
                      ) : (
                        formSheetNames.map((sheetName) => {
                          const isDefault = resolvedPacket.defaultSelectedSheets.has(sheetName);
                          const isIncluded = resolvedPacket.allSelectedSheets.has(sheetName);
                          const isCustomAdded = isIncluded && !isDefault;
                          const isCustomExcluded = !isIncluded && isDefault;
                          return (
                            <label
                              key={sheetName}
                              className="flex items-center gap-2 px-2 py-1.5 cursor-pointer hover:bg-[#F8FAFC]"
                            >
                              <input
                                type="checkbox"
                                checked={isIncluded}
                                onChange={(e) => handleToggleSheetInPacket(sheetName, e.target.checked)}
                                className="w-3 h-3 accent-[#106C43] shrink-0"
                              />
                              <span
                                className={`truncate flex-1 ${
                                  isCustomExcluded
                                    ? "line-through text-[#94A3B8]"
                                    : isIncluded
                                    ? "text-[#0F172A] font-medium"
                                    : "text-[#64748B]"
                                }`}
                                title={sheetName}
                              >
                                {sheetName}
                              </span>
                              {isCustomAdded && (
                                <span className="text-[9px] font-semibold text-[#14532D] bg-[#DCFCE7] px-1 py-0.5 rounded shrink-0">
                                  + Added
                                </span>
                              )}
                              {isCustomExcluded && (
                                <span className="text-[9px] font-semibold text-[#92400E] bg-[#FEF3C7] px-1 py-0.5 rounded shrink-0">
                                  − Excluded
                                </span>
                              )}
                              {isDefault && !isCustomExcluded && (
                                <span className="text-[9px] text-[#64748B] shrink-0">Default</span>
                              )}
                            </label>
                          );
                        })
                      )}
                    </div>
                  </div>
                )}

                {usePacketRules && showPacketChecklist && resolvedPacket && (
                  <div className="pt-1.5 border-t border-[#E2E6EC] space-y-1 max-h-40 overflow-y-auto text-[10px]">
                    <p className="text-[#64748B] font-medium">
                      {ACCOUNT_PACKET_LABELS[packetType]} ·{" "}
                      {resolvedPacket.effectiveCategory === "saving" ? "Saving" : "Current"}
                      {packetType === "joint-minor-eos"
                        ? ` · Provider: ${resolvedPacket.effectiveProviderIsBusiness ? "Business/Self-Emp" : "Salaried/Govt"}`
                        : ""}
                    </p>
                    {resolvedPacket.checklist.map((item) => (
                      <div key={item.id} className="flex items-center justify-between gap-2">
                        <span className={item.found ? "text-[#14532D]" : "text-[#92400E]"}>
                          {item.found ? "✓" : "○"} {item.label}
                        </span>
                        <span className="text-[#64748B] truncate max-w-[110px]">
                          {item.found ? item.matchedSheets.join(", ") : "not in workbook"}
                        </span>
                      </div>
                    ))}
                  </div>
                )}
              </div>

              <div className="divide-y divide-[#F1F5F9] max-h-[340px] overflow-y-auto">
                {activeProfile.sheets.map((sheet) => {
                  const checked = selectedSheets.has(sheet.name);
                  const fields = sheetFieldsMap.get(sheet.name) || [];
                  const excludedSet = excludedFieldsBySheet[sheet.name];
                  const excludedCount = excludedSet ? [...excludedSet].filter((id) => fields.some((f) => f.id === id)).length : 0;
                  const keptCount = Math.max(0, fields.length - excludedCount);
                  const isExpanded = expandedFieldSheet === sheet.name && checked;

                  return (
                    <div key={sheet.name} className="px-4 py-2">
                      <div className="flex items-center justify-between gap-2 text-xs">
                        <label className="flex items-center gap-2.5 min-w-0 cursor-pointer flex-1">
                          <input
                            type="checkbox"
                            checked={checked}
                            onChange={() => toggleSheet(sheet.name)}
                            className="w-3.5 h-3.5 accent-[#106C43] shrink-0"
                          />
                          <span className="font-medium text-[#0F172A] truncate">
                            {sheet.name}
                          </span>
                        </label>
                        <div className="flex items-center gap-1.5 shrink-0">
                          {sheet.name !== activeProfile.masterSheetName && (
                            <span
                              title="Read-only form sheet — never modified in Excel"
                              className="inline-flex items-center gap-0.5 text-[10px] font-medium text-[#106C43]"
                            >
                              <Lock className="w-2.5 h-2.5" aria-hidden="true" />
                              RO
                            </span>
                          )}
                          {checked && fields.length > 0 && (
                            <button
                              type="button"
                              onClick={() => setExpandedFieldSheet(isExpanded ? null : sheet.name)}
                              className="inline-flex items-center gap-0.5 text-[10px] font-medium text-[#334155] hover:text-[#106C43] tabular-nums"
                            >
                              {keptCount}/{fields.length}
                              {isExpanded ? (
                                <ChevronUp className="w-3 h-3" aria-hidden="true" />
                              ) : (
                                <ChevronDown className="w-3 h-3" aria-hidden="true" />
                              )}
                            </button>
                          )}
                          {sheet.name !== activeProfile.masterSheetName && onUpdateProfile && (
                            <button
                              type="button"
                              onClick={() => {
                                setSelectedSheets((prev) => {
                                  const next = new Set(prev);
                                  next.delete(sheet.name);
                                  return next;
                                });
                                onUpdateProfile({
                                  ...activeProfile,
                                  sheets: activeProfile.sheets.filter((s) => s.name !== sheet.name),
                                });
                              }}
                              title={`Remove "${sheet.name}" from app list (original .xlsx untouched — Re-study restores all)`}
                              aria-label={`Remove sheet ${sheet.name}`}
                              className="p-0.5 text-[#94A3B8] hover:text-[#DC2626] hover:bg-[#FEF2F2] rounded transition-colors"
                            >
                              <X className="w-3 h-3" aria-hidden="true" />
                            </button>
                          )}
                        </div>
                      </div>

                      {isExpanded && (
                        <div className="mt-2 pt-2 border-t border-[#F1F5F9] space-y-1.5">
                          <div className="flex items-center justify-between text-[10px] text-[#64748B] px-1">
                            <span>Keep fields in PDF:</span>
                            <div className="flex items-center gap-2">
                              <button
                                type="button"
                                onClick={() => setSheetFieldsMode(sheet.name, "all")}
                                className="text-[#106C43] font-medium hover:underline"
                              >
                                All
                              </button>
                              <button
                                type="button"
                                onClick={() => setSheetFieldsMode(sheet.name, "filled")}
                                className="text-[#334155] hover:underline"
                              >
                                Filled
                              </button>
                              <button
                                type="button"
                                onClick={() => setSheetFieldsMode(sheet.name, "none")}
                                className="text-[#64748B] hover:underline"
                              >
                                None
                              </button>
                            </div>
                          </div>
                          <div className="max-h-44 overflow-y-auto divide-y divide-[#F8FAFC] border border-[#E2E6EC] rounded bg-[#FAFBFD]">
                            {fields.map((f) => {
                              const isKept = !excludedSet?.has(f.id);
                              return (
                                <label
                                  key={f.id}
                                  className="px-2.5 py-1.5 flex items-center justify-between gap-2 text-[11px] cursor-pointer hover:bg-white"
                                >
                                  <span className="flex items-center gap-2 min-w-0">
                                    <input
                                      type="checkbox"
                                      checked={isKept}
                                      onChange={() => toggleSheetField(sheet.name, f.id)}
                                      className="w-3 h-3 accent-[#106C43] shrink-0"
                                    />
                                    <span className="truncate font-medium text-[#334155]">
                                      {f.label}
                                    </span>
                                  </span>
                                  <span
                                    dir="auto"
                                    className={`truncate max-w-[92px] text-[10px] font-mono ${
                                      f.value.trim() ? "text-[#106C43]" : "text-[#94A3B8] italic"
                                    }`}
                                  >
                                    {f.value.trim() || "(blank)"}
                                  </span>
                                </label>
                              );
                            })}
                          </div>
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
              <div className="px-4 py-2 border-t border-[#ECEFF4] bg-[#F7FEF9] text-[10px] text-[#14532D] flex items-center gap-1.5">
                <Lock className="w-3 h-3 shrink-0 text-[#106C43]" aria-hidden="true" />
                <span>Original Excel &amp; form sheets stay read-only — changes apply only to PDF/print output.</span>
              </div>
            </div>

            {/* 2. Select Files / Applicant Records (supports Joint!) */}
            <div className="bg-white border border-[#E2E6EC] rounded-lg overflow-hidden">
              <div className="px-4 py-2.5 border-b border-[#ECEFF4] bg-[#FAFBFD] flex items-center justify-between gap-2">
                <h3 className="text-xs font-semibold text-[#0F172A] flex items-center gap-1.5">
                  <Users className="w-3.5 h-3.5 text-[#106C43]" aria-hidden="true" />
                  2. Applicants / Files ({selectedRecordIds.size})
                </h3>
                <div className="flex items-center gap-2.5">
                  {availableRecords.length > 1 && (
                    <button
                      type="button"
                      onClick={() =>
                        setSelectedRecordIds(
                          selectedRecordIds.size === availableRecords.length
                            ? new Set([availableRecords[0].id])
                            : new Set(availableRecords.map((r) => r.id))
                        )
                      }
                      className="text-[11px] text-[#106C43] font-medium hover:underline"
                    >
                      {selectedRecordIds.size === availableRecords.length ? "Only first" : "Select all"}
                    </button>
                  )}
                  {availableRecords.length > 0 && onClearAllApplicants && (
                    <button
                      type="button"
                      onClick={() => {
                        onClearAllApplicants();
                        setSelectedRecordIds(new Set());
                        setStatusNotice("Cleared all applicant records.");
                      }}
                      className="text-[11px] text-[#DC2626] font-medium hover:underline"
                      title="Delete all loaded customer records so data never mixes"
                    >
                      Clear all
                    </button>
                  )}
                </div>
              </div>

              {availableRecords.length === 0 ? (
                <p className="px-4 py-4 text-xs text-[#64748B]">
                  No extracted PDF or Master Sheet records yet — previewing workbook defaults.
                </p>
              ) : (
                <>
                  <div className="divide-y divide-[#F1F5F9] max-h-48 overflow-y-auto">
                    {availableRecords.map((rec) => {
                      const checked = selectedRecordIds.has(rec.id);
                      const canDelete =
                        (rec.id === "current-pdf" && Boolean(onClearCurrentPdf)) ||
                        (rec.id.startsWith("batch-") && Boolean(onDeleteBatchItem)) ||
                        (rec.id.startsWith("row-") && Boolean(onDeleteMasterRow));
                      return (
                        <div
                          key={rec.id}
                          className="px-4 py-2 flex items-start gap-2.5 text-xs hover:bg-[#FAFBFD]"
                        >
                          <label className="flex items-start gap-2.5 flex-1 min-w-0 cursor-pointer">
                            <input
                              type="checkbox"
                              checked={checked}
                              onChange={() => toggleRecord(rec.id)}
                              className="w-3.5 h-3.5 accent-[#106C43] mt-0.5 shrink-0"
                            />
                            <div className="min-w-0 flex-1">
                              <p dir="auto" className="font-medium text-[#0F172A] truncate">
                                {rec.label}
                              </p>
                              <p className="text-[11px] text-[#64748B] truncate">
                                {rec.role} · {rec.sourceFile}
                              </p>
                            </div>
                          </label>
                          {canDelete && (
                            <button
                              type="button"
                              onClick={() => {
                                if (rec.id === "current-pdf") onClearCurrentPdf?.();
                                else if (rec.id.startsWith("batch-"))
                                  onDeleteBatchItem?.(rec.id.slice("batch-".length));
                                else if (rec.id.startsWith("row-"))
                                  onDeleteMasterRow?.(rec.id.slice("row-".length));
                                setSelectedRecordIds((prev) => {
                                  const next = new Set(prev);
                                  next.delete(rec.id);
                                  return next;
                                });
                              }}
                              title={`Delete "${rec.label}"`}
                              aria-label={`Delete ${rec.label}`}
                              className="p-1 text-[#94A3B8] hover:text-[#DC2626] rounded hover:bg-[#FEF2F2] shrink-0"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          )}
                        </div>
                      );
                    })}
                  </div>
                  <div className="px-4 py-3 border-t border-[#D1FAE5] bg-[#F2FBF6] space-y-2.5">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-semibold text-[#065F46]">
                        Batch / Joint Packet Mode
                      </span>
                      {jointPacketMode !== "single" && rawSelectedRecords.length >= 2 && (
                        <button
                          type="button"
                          onClick={handleSwapJointRoles}
                          className="inline-flex items-center gap-1 text-[10px] font-medium text-[#106C43] hover:underline"
                        >
                          <ArrowLeftRight className="w-3 h-3" aria-hidden="true" />
                          Swap Roles
                        </button>
                      )}
                    </div>
                    <div className="grid grid-cols-3 gap-1.5 text-[10px] font-semibold">
                      {([
                        ["single", "Single"],
                        ["joint-dependent", "Joint / Dependent"],
                        ["joint-minor-eos", "Minor (E/S)"],
                      ] as const).map(([mode, label]) => (
                        <button
                          key={mode}
                          type="button"
                          onClick={() => {
                            setJointPacketMode(mode);
                            if (mode === "joint-minor-eos") {
                              setPacketType("joint-minor-eos");
                              setUsePacketRules(true);
                            }
                            if (mode !== "single") setCombineJointRecords(false);
                          }}
                          className={`px-2 py-1.5 rounded border transition-colors ${
                            jointPacketMode === mode
                              ? "bg-[#106C43] text-white border-[#106C43] shadow-sm"
                              : "bg-white text-[#334155] border-[#CBD5E1] hover:border-[#106C43]"
                          }`}
                        >
                          {label}
                        </button>
                      ))}
                    </div>

                    {jointPacketMode !== "single" ? (
                        <div className="space-y-2 text-[11px]">
                          <label className="block space-y-1">
                            <span className="text-[10px] text-[#64748B] block">
                              Shared Account Title (kept identical on both packets)
                            </span>
                            <input
                              type="text"
                              dir="auto"
                              value={sharedAccountTitle}
                              onChange={(e) => setSharedAccountTitle(e.target.value)}
                              placeholder="e.g. Ali Raza & Sara Ali"
                              className="w-full px-2 py-1 text-[11px] bg-white border border-[#CBD5E1] rounded"
                            />
                          </label>
                          <div className="space-y-1">
                            {activeRecords.map((rec) => {
                              const isDep = Boolean(rec.incomeStatus?.isDependent);
                              return (
                                <div
                                  key={rec.id}
                                  className="px-2 py-1.5 bg-white border border-[#E2E6EC] rounded flex items-center justify-between gap-2"
                                >
                                  <div className="min-w-0">
                                    <p dir="auto" className="font-medium text-[#0F172A] truncate">
                                      {rec.customerName || rec.label}
                                    </p>
                                    <p className="text-[10px] text-[#64748B] truncate">
                                      {isDep
                                        ? `Funds: ${rec.fundsProviderName || "Provider"}${rec.fundsProviderSource ? ` (${rec.fundsProviderSource})` : ""}`
                                        : `Income: ${rec.incomeStatus?.reason || "Source"}`}
                                    </p>
                                  </div>
                                  <span
                                    className={`text-[9px] font-semibold px-1.5 py-0.5 rounded shrink-0 ${
                                      isDep
                                        ? "bg-[#FEF3C7] text-[#92400E]"
                                        : "bg-[#ECFDF3] text-[#14532D]"
                                    }`}
                                  >
                                    {jointPacketMode === "joint-minor-eos"
                                      ? isDep
                                        ? "Minor"
                                        : "Guardian"
                                      : isDep
                                      ? "Dependent"
                                      : "Provider"}
                                  </span>
                                </div>
                              );
                            })}
                          </div>
                          <p className="text-[10px] text-[#64748B]">
                            Generates {activeRecords.length} separate form packets — Account Title stays shared, Customer Name &amp; personal details change per individual.
                          </p>
                        </div>
                      ) : (
                        <label className="flex items-start gap-2 text-[11px] text-[#334155] cursor-pointer">
                          <input
                            type="checkbox"
                            checked={combineJointRecords}
                            onChange={(e) => setCombineJointRecords(e.target.checked)}
                            className="w-3.5 h-3.5 accent-[#106C43] mt-0.5 shrink-0"
                          />
                          <span>
                            Combine selected joint holders into 1 shared form packet (maps Joint/2nd Applicant labels automatically)
                          </span>
                        </label>
                      )}
                  </div>
                  {onUpdateRecordField && activeTemplate && rawSelectedRecords[0] && (
                    <div className="border-t border-[#ECEFF4] bg-[#FAFBFD]">
                      <button
                        type="button"
                        onClick={() => setShowQuickEdit((v) => !v)}
                        className="w-full px-4 py-2 flex items-center justify-between text-[11px] font-medium text-[#334155] hover:text-[#106C43]"
                      >
                        <span className="inline-flex items-center gap-1.5">
                          <Pencil className="w-3 h-3" aria-hidden="true" />
                          Quick edit: {rawSelectedRecords[0].customerName || rawSelectedRecords[0].label}
                        </span>
                        {showQuickEdit ? (
                          <ChevronUp className="w-3.5 h-3.5" aria-hidden="true" />
                        ) : (
                          <ChevronDown className="w-3.5 h-3.5" aria-hidden="true" />
                        )}
                      </button>
                      {showQuickEdit && (
                        <div className="px-4 pb-3 space-y-2 border-t border-[#ECEFF4]">
                          <div className="pt-2 flex items-center justify-between text-[10px] text-[#64748B]">
                            <span>Changes apply live to preview, .xlsx &amp; PDF</span>
                            <button
                              type="button"
                              onClick={() => {
                                const rec = rawSelectedRecords[0];
                                let changed = 0;
                                for (const f of activeTemplate.fields) {
                                  const raw = rec.values[f.key] ?? "";
                                  if (!raw.trim()) continue;
                                  const norm = normalizeBankingFieldValue(f.key, raw, f.type);
                                  if (norm !== raw) {
                                    onUpdateRecordField(rec.id, f.key, norm);
                                    changed += 1;
                                  }
                                }
                                setStatusNotice(
                                  changed > 0
                                    ? `Cleaned & formatted ${changed} ${changed === 1 ? "field" : "fields"}.`
                                    : "Selected record is already cleanly formatted."
                                );
                              }}
                              className="inline-flex items-center gap-1 text-[#106C43] font-semibold hover:underline"
                            >
                              <Wand2 className="w-3 h-3" aria-hidden="true" />
                              Clean format
                            </button>
                          </div>
                          <div className="max-h-56 overflow-y-auto space-y-1.5 pr-1">
                            {activeTemplate.fields.map((f) => {
                              const rec = rawSelectedRecords[0];
                              const val = rec.values[f.key] ?? "";
                              return (
                                <label key={f.id} className="block space-y-0.5 text-[10px]">
                                  <span className="text-[#64748B] truncate block">{f.label}</span>
                                  <input
                                    type="text"
                                    dir="auto"
                                    value={val}
                                    onChange={(e) => onUpdateRecordField(rec.id, f.key, e.target.value)}
                                    className="w-full px-2 py-1 text-[11px] text-[#0F172A] bg-white border border-[#D4DAE3] rounded focus:outline-none focus:ring-1 focus:ring-[#106C43]"
                                  />
                                </label>
                              );
                            })}
                          </div>
                        </div>
                      )}
                    </div>
                  )}
                </>
              )}
            </div>

            {/* 3. Page & Print Configuration */}
            <div className="bg-white border border-[#E2E6EC] rounded-lg p-4 space-y-3">
              <div className="flex items-center justify-between gap-2">
                <h3 className="text-xs font-semibold text-[#0F172A]">
                  3. Page &amp; Print Style
                </h3>
                <span className="text-[10px] font-medium text-[#106C43]">
                  {config.useExcelPrintSetup !== false ? "Excel Native" : "Custom"}
                </span>
              </div>

              <div className="space-y-1.5 rounded-md border border-[#E2E6EC] bg-[#FAFBFD] p-2.5 text-xs">
                <div className="flex items-center justify-between gap-2">
                  <span className="font-semibold text-[#0F172A]">PDF Engine (Optional)</span>
                  <span className="text-[10px] text-[#64748B]">
                    {desktopApi?.isElectron
                      ? hasNativeExcel
                        ? "Excel ready"
                        : "Windows Excel"
                      : "Desktop optional"}
                  </span>
                </div>
                <div className="grid grid-cols-2 gap-1.5">
                  <button
                    type="button"
                    onClick={() => setPdfEngine("builtin")}
                    className={`px-2 py-1.5 rounded text-[11px] font-medium border text-center transition-colors ${
                      pdfEngine === "builtin"
                        ? "bg-[#106C43] text-white border-[#106C43]"
                        : "bg-white text-[#334155] border-[#D4DAE3] hover:bg-[#F8FAFC]"
                    }`}
                  >
                    Built-in PDF / Print
                  </button>
                  <button
                    type="button"
                    onClick={() => setPdfEngine("excel")}
                    className={`px-2 py-1.5 rounded text-[11px] font-medium border text-center transition-colors ${
                      pdfEngine === "excel"
                        ? "bg-[#106C43] text-white border-[#106C43]"
                        : "bg-white text-[#334155] border-[#D4DAE3] hover:bg-[#F8FAFC]"
                    }`}
                  >
                    Excel (Background)
                  </button>
                </div>
                <p className="text-[10px] text-[#64748B] leading-snug">
                  {pdfEngine === "excel"
                    ? desktopApi?.isElectron
                      ? "Microsoft Excel runs silently in the background to export exact Print Areas, page breaks, fonts & logos."
                      : "Available in the Windows Desktop app when Microsoft Excel is installed. Using Built-in PDF/Print in browser."
                    : "Built-in PDF matches Live Preview and direct Print identically."}
                </p>
              </div>

              <label className="flex items-start gap-2 cursor-pointer text-xs text-[#0F172A] bg-[#F2FBF6] border border-[#BBF7D0] rounded px-2.5 py-2">
                <input
                  type="checkbox"
                  checked={config.useExcelPrintSetup !== false}
                  onChange={(e) => setConfig({ ...config, useExcelPrintSetup: e.target.checked })}
                  className="w-3.5 h-3.5 accent-[#106C43] mt-0.5 shrink-0"
                />
                <span>
                  Use each sheet&apos;s exact Excel print style (paper size, orientation, margins &amp; print area)
                </span>
              </label>

              <div className="grid grid-cols-3 gap-2 text-xs">
                <label className="space-y-1">
                  <span className="text-[11px] text-[#64748B] block">Paper</span>
                  <select
                    value={config.paperSize}
                    onChange={(e) =>
                      setConfig({ ...config, paperSize: e.target.value as FormPrintConfig["paperSize"] })
                    }
                    className="w-full px-2 py-1.5 bg-white border border-[#D4DAE3] rounded"
                  >
                    <option value="A4">A4</option>
                    <option value="Letter">Letter</option>
                    <option value="Legal">Legal</option>
                  </select>
                </label>
                <label className="space-y-1">
                  <span className="text-[11px] text-[#64748B] block">Layout</span>
                  <select
                    value={config.orientation}
                    onChange={(e) =>
                      setConfig({ ...config, orientation: e.target.value as FormPrintConfig["orientation"] })
                    }
                    className="w-full px-2 py-1.5 bg-white border border-[#D4DAE3] rounded"
                  >
                    <option value="portrait">Portrait</option>
                    <option value="landscape">Landscape</option>
                  </select>
                </label>
                <label className="space-y-1">
                  <span className="text-[11px] text-[#64748B] block">Margins</span>
                  <select
                    value={config.margins}
                    onChange={(e) =>
                      setConfig({ ...config, margins: e.target.value as FormPrintConfig["margins"] })
                    }
                    className="w-full px-2 py-1.5 bg-white border border-[#D4DAE3] rounded"
                  >
                    <option value="narrow">Narrow</option>
                    <option value="normal">Normal</option>
                    <option value="wide">Wide</option>
                  </select>
                </label>
              </div>

              <div className="grid grid-cols-2 gap-2 text-xs">
                <label className="block space-y-1">
                  <span className="text-[11px] text-[#64748B] block">
                    Page range (e.g. 1, 3-4)
                  </span>
                  <input
                    type="text"
                    value={config.pageRange}
                    onChange={(e) => setConfig({ ...config, pageRange: e.target.value })}
                    placeholder="All pages"
                    className="w-full px-2.5 py-1.5 font-mono text-xs bg-[#F8FAFC] border border-[#D4DAE3] rounded focus:outline-none focus:ring-2 focus:ring-[#106C43]/30"
                  />
                </label>
                <label className="block space-y-1" title="When Excel forms point to a fixed row like =Data!B2, enter 2 to overwrite that exact row in the exported copy">
                  <span className="text-[11px] text-[#64748B] block">
                    Target Data row{detectedSourceRow ? ` (links to #${detectedSourceRow})` : ""}
                  </span>
                  <input
                    type="number"
                    min={activeProfile ? activeProfile.headerRow + 1 : 2}
                    value={targetRowInput}
                    onChange={(e) => setTargetRowInput(e.target.value)}
                    placeholder={detectedSourceRow ? `Auto (row ${detectedSourceRow})` : "Auto"}
                    className="w-full px-2.5 py-1.5 font-mono text-xs bg-[#F8FAFC] border border-[#D4DAE3] rounded focus:outline-none focus:ring-2 focus:ring-[#106C43]/30"
                  />
                </label>
              </div>

              <label className="block space-y-1 text-xs">
                <span className="text-[11px] text-[#64748B] block">
                  Custom header title (optional)
                </span>
                <input
                  type="text"
                  value={config.headerTitle}
                  onChange={(e) => setConfig({ ...config, headerTitle: e.target.value })}
                  placeholder="Uses Excel sheet name"
                  className="w-full px-2.5 py-1.5 text-xs bg-[#F8FAFC] border border-[#D4DAE3] rounded focus:outline-none focus:ring-2 focus:ring-[#106C43]/30"
                />
              </label>

              <div className="space-y-1.5 pt-1 text-xs text-[#334155]">
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={config.autoFillFormSlots}
                    onChange={(e) => setConfig({ ...config, autoFillFormSlots: e.target.checked })}
                    className="w-3.5 h-3.5 accent-[#106C43]"
                  />
                  <span>Overlay extracted PDF data on blank form cells (PDF preview only — never edits Excel)</span>
                </label>
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={config.fitToWidth}
                    onChange={(e) => setConfig({ ...config, fitToWidth: e.target.checked })}
                    className="w-3.5 h-3.5 accent-[#106C43]"
                  />
                  <span>Fit columns to page width</span>
                </label>
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={config.showGridlines}
                    onChange={(e) => setConfig({ ...config, showGridlines: e.target.checked })}
                    className="w-3.5 h-3.5 accent-[#106C43]"
                  />
                  <span>Show cell borders / gridlines</span>
                </label>
                <label className="flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={config.showHeaderFooter}
                    onChange={(e) => setConfig({ ...config, showHeaderFooter: e.target.checked })}
                    className="w-3.5 h-3.5 accent-[#106C43]"
                  />
                  <span>Include sheet header &amp; page footer</span>
                </label>
              </div>
            </div>
          </div>

          {/* Right Live Paginated Print Preview */}
          <div className="xl:col-span-8 space-y-3 min-w-0">
            <div className="bg-white border border-[#E2E6EC] rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-3">
              <div className="space-y-0.5 min-w-0">
                <div className="text-xs text-[#475569] tabular-nums">
                  <strong className="text-[#0F172A]">
                    {previewMode === "excel" ? "Excel native print preview:" : "Live preview:"}
                  </strong>{" "}
                  {pagesToExport.length} of {allPages.length} {allPages.length === 1 ? "page" : "pages"} selected · {config.paperSize} {config.orientation}
                </div>
                <p className="text-[11px] text-[#64748B]">
                  {previewMode === "excel"
                    ? "Exact Microsoft Excel Print Areas, page breaks, fonts & margins"
                    : desktopApi?.isElectron && hasNativeExcel
                    ? "Fast HTML approximation · Switch to Preview via Excel for exact Excel print margins"
                    : "Built-in vector print approximation"}
                  {lastPdfEngineUsed && (
                    <>
                      <span aria-hidden="true"> · </span>
                      <span>Last PDF: {lastPdfEngineUsed === "excel" ? "Microsoft Excel" : "Built-in Vector"}</span>
                    </>
                  )}
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2 text-xs shrink-0">
                {desktopApi?.isElectron &&
                  hasNativeExcel &&
                  typeof desktopApi.previewPdfNativeExcel === "function" && (
                    <div className="inline-flex items-center gap-0.5 p-0.5 bg-[#F1F5F9] rounded-md">
                      <button
                        type="button"
                        onClick={() => setPreviewMode("html")}
                        className={`px-2.5 py-1 text-[11px] font-medium rounded whitespace-nowrap transition-colors ${
                          previewMode === "html"
                            ? "bg-white text-[#0F172A] shadow-sm"
                            : "text-[#475569] hover:text-[#0F172A]"
                        }`}
                      >
                        Fast HTML
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          if (nativePreviewUrl && !nativePreviewDirty) {
                            setPreviewMode("excel");
                          } else {
                            handleGenerateNativePreview();
                          }
                        }}
                        disabled={isGeneratingNativePreview || pagesToExport.length === 0 || !workbookBuffer}
                        className={`px-2.5 py-1 text-[11px] font-medium rounded whitespace-nowrap transition-colors disabled:opacity-45 ${
                          previewMode === "excel"
                            ? "bg-[#106C43] text-white shadow-sm"
                            : "text-[#334155] hover:text-[#0F172A]"
                        }`}
                      >
                        {isGeneratingNativePreview ? "Rendering..." : "Preview via Excel"}
                      </button>
                    </div>
                  )}
                {previewMode === "excel" && (
                  <button
                    type="button"
                    onClick={handleGenerateNativePreview}
                    disabled={isGeneratingNativePreview || pagesToExport.length === 0 || !workbookBuffer}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded hover:bg-[#F8FAFC] disabled:opacity-45 whitespace-nowrap"
                  >
                    <RefreshCw className={`w-3 h-3 ${isGeneratingNativePreview ? "animate-spin" : ""}`} aria-hidden="true" />
                    Refresh Excel
                  </button>
                )}
                {previewMode === "html" && (
                  <div className="flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => setZoom((z) => Math.max(50, z - 25))}
                      disabled={zoom <= 50}
                      aria-label="Zoom out"
                      className="p-1 text-[#475569] border border-[#E2E6EC] rounded hover:bg-[#F8FAFC] disabled:opacity-40"
                    >
                      <ZoomOut className="w-3.5 h-3.5" />
                    </button>
                    <span className="w-11 text-center font-mono tabular-nums text-[#0F172A]">
                      {zoom}%
                    </span>
                    <button
                      type="button"
                      onClick={() => setZoom((z) => Math.min(125, z + 25))}
                      disabled={zoom >= 125}
                      aria-label="Zoom in"
                      className="p-1 text-[#475569] border border-[#E2E6EC] rounded hover:bg-[#F8FAFC] disabled:opacity-40"
                    >
                      <ZoomIn className="w-3.5 h-3.5" />
                    </button>
                  </div>
                )}
              </div>
            </div>

            {sanityIssues.length > 0 && (
              <div className="bg-[#FFFBEB] border border-[#FDE68A] rounded-lg px-4 py-2.5 text-xs text-[#92400E] space-y-1">
                <div className="flex items-center gap-2 font-semibold">
                  <AlertTriangle className="w-3.5 h-3.5 shrink-0 text-[#B45309]" aria-hidden="true" />
                  <span>
                    Pre-export check: {sanityIssues.length} {sanityIssues.length === 1 ? "item" : "items"} to review
                  </span>
                </div>
                <div className="flex flex-wrap gap-x-3 gap-y-0.5 text-[11px] text-[#78350F]">
                  {sanityIssues.slice(0, 4).map((iss, idx) => (
                    <span key={`${iss.fieldLabel}-${idx}`}>
                      <strong>{iss.fieldLabel}:</strong> {iss.message}
                    </span>
                  ))}
                  {sanityIssues.length > 4 && (
                    <span className="font-medium">+{sanityIssues.length - 4} more</span>
                  )}
                </div>
              </div>
            )}

            {allPages.length === 0 ? (
              <div className="bg-white border border-[#E2E6EC] rounded-lg px-6 py-16 text-center">
                <FileText className="w-8 h-8 mx-auto text-[#94A3B8]" aria-hidden="true" />
                <p className="mt-3 text-sm font-medium text-[#0F172A]">
                  Select at least one Excel sheet to preview
                </p>
              </div>
            ) : previewMode === "excel" && nativePreviewUrl ? (
              <div className="space-y-2">
                {nativePreviewDirty && (
                  <div className="px-4 py-2 bg-[#FFFBEB] border border-[#FDE68A] rounded-lg flex items-center justify-between gap-2 text-xs text-[#92400E]">
                    <span>Forms or data changed since this Excel render.</span>
                    <button
                      type="button"
                      onClick={handleGenerateNativePreview}
                      disabled={isGeneratingNativePreview}
                      className="px-2.5 py-1 text-[11px] font-medium bg-white border border-[#F59E0B] rounded hover:bg-[#FEF3C7] whitespace-nowrap"
                    >
                      {isGeneratingNativePreview ? "Rendering..." : "Update Excel preview"}
                    </button>
                  </div>
                )}
                <iframe
                  title="Microsoft Excel Native Print Preview"
                  src={nativePreviewUrl}
                  className="w-full h-[760px] bg-white border border-[#CBD5E1] rounded-lg"
                />
              </div>
            ) : (
              <div className="space-y-4 max-h-[760px] overflow-auto pr-1 pb-2">
                {allPages.map((page) => {
                  const inRange = allowedByRange.has(page.pageNumber);
                  const included = inRange && !excludedPageIds.has(page.id);
                  return (
                    <div
                      key={page.id}
                      className={`bg-white border rounded-lg overflow-hidden transition-opacity ${
                        included ? "border-[#CBD5E1]" : "border-[#E2E6EC] opacity-55"
                      }`}
                    >
                      {/* Per-page selector strip */}
                      <div className="px-4 py-2 bg-[#FAFBFD] border-b border-[#ECEFF4] flex flex-wrap items-center justify-between gap-2 text-xs">
                        <label className="flex items-center gap-2 cursor-pointer font-medium text-[#0F172A]">
                          <input
                            type="checkbox"
                            checked={included}
                            disabled={!inRange}
                            onChange={() => togglePageInclude(page.id)}
                            className="w-3.5 h-3.5 accent-[#106C43]"
                          />
                          <span>
                            Page {page.pageNumber} · {page.sheetName}
                          </span>
                        </label>
                        <span className="text-[11px] text-[#64748B]">
                          {(() => {
                            const ps = config.useExcelPrintSetup !== false ? page.printSetup : undefined;
                            const orient = ps?.orientation || config.orientation;
                            const paper = ps?.paperSize || config.paperSize;
                            const areaTag = ps?.printArea ? ` · Area ${ps.printArea}` : "";
                            return `${paper} ${orient}${areaTag} · ${page.recordLabel}${!inRange ? " (outside range)" : ""}`;
                          })()}
                        </span>
                      </div>

                      {/* Exact Print-Matched Live Preview (Single Source of Truth with Print & Built-in PDF) */}
                      <div className="p-3 sm:p-5 bg-[#E2E8F0]/60 overflow-x-auto">
                        <PreviewPageFrame
                          page={page}
                          config={config}
                          workbookName={activeProfile.fileName}
                          zoom={zoom}
                        />
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
};
