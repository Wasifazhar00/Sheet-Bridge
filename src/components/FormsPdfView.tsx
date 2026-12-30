import React, { useDeferredValue, useEffect, useMemo, useRef, useState } from "react";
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
  Loader2,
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
import { PreviewPageFrame } from "./PreviewPageFrame";
import {
  BottomResizeHandle,
  LayoutLockControls,
  usePanelLayout,
  VerticalSplitHandle,
} from "./ResizableSplit";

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
  lockedExcelCellRefs?: Set<string>;
  excludedPdfCellRefs?: Set<string>;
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
  showGridlines: false,
  showHeaderFooter: false,
  headerTitle: "",
  autoFillFormSlots: false,
  includeEmptyRows: true,
  pageRange: "",
  useExcelPrintSetup: true,
};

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
  lockedExcelCellRefs,
  excludedPdfCellRefs,
  activeFormSheetNames,
  blockedMappings,
}) => {
  const uploadRef = useRef<HTMLInputElement>(null);
  const [workbookBuffer, setWorkbookBuffer] = useState<ArrayBuffer | null>(null);
  const [visualsBySheet, setVisualsBySheet] = useState<Record<string, WorkbookSheetVisuals>>({});
  const [loadError, setLoadError] = useState<string | null>(null);
  const [statusNotice, setStatusNotice] = useState<string | null>(null);
  const [isExporting, setIsExporting] = useState(false);
  const [exportOverlayTitle, setExportOverlayTitle] = useState<string>("Working...");
  const [exportOverlayDetail, setExportOverlayDetail] = useState<string>("");
  const formsSplitRef = useRef<HTMLDivElement>(null);
  const {
    layout: formsLayout,
    isDesktop: isFormsDesktop,
    setLeftPct: setFormsLeftPct,
    setPanelHeight: setFormsPanelHeight,
    toggleLock: toggleFormsLock,
    resetLayout: resetFormsLayout,
  } = usePanelLayout("sb_layout_forms_v1", {
    leftPct: 28,
    panelHeight: 760,
    locked: false,
  });
  const [formsLeftCollapsed, setFormsLeftCollapsed] = useState(false);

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
  const [zoom, setZoom] = useState<number>(() => {
    try {
      const saved = Number(localStorage.getItem("sb_pref_forms_zoom_v1"));
      if ([50, 75, 100, 125].includes(saved)) return saved;
    } catch {
      // Ignore storage errors
    }
    return 100;
  });
  useEffect(() => {
    try {
      localStorage.setItem("sb_pref_forms_zoom_v1", String(zoom));
    } catch {
      // Ignore storage errors
    }
  }, [zoom]);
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
  const [inspectorTab, setInspectorTab] = useState<"forms" | "applicants" | "print">("forms");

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
  }, [
    selectedSheets,
    selectedRecordIds,
    excludedPageIds,
    targetRowInput,
    currentExtraction,
    packetType,
    selectedFieldKeys,
    lockedExcelCellRefs,
    excludedPdfCellRefs,
  ]);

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
        selectedFieldKeys,
        lockedExcelCellRefs,
        excludedPdfCellRefs,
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
  }, [currentExtraction, currentPdfName, currentRole, batchItems, masterRows, activeTemplateId, selectedFieldKeys, lockedExcelCellRefs, excludedPdfCellRefs]);

  const prevProfileIdRef = useRef<string | null>(null);

  // Load stored workbook buffer + read-only OpenXML visual fidelity whenever active workbook changes or is re-filled
  useEffect(() => {
    let alive = true;
    const nextId = activeProfile?.id ?? null;
    const isSameProfileRefresh = Boolean(nextId && prevProfileIdRef.current === nextId);
    prevProfileIdRef.current = nextId;

    if (!isSameProfileRefresh) {
      setWorkbookBuffer(null);
      setVisualsBySheet({});
      setExcludedPageIds(new Set());
      setExcludedFieldsBySheet({});
      setExpandedFieldSheet(null);
    }
    setLoadError(null);
    if (!activeProfile) {
      setStatusNotice(null);
      return;
    }

    if (!isSameProfileRefresh) {
      setStatusNotice(null);
      // Default to Form sheets if any exist; packet sync effect narrows this automatically when Account Packet rules are active
      const formSheets = activeProfile.sheets.filter((s) => s.role === "form").map((s) => s.name);
      const defaultSet = formSheets.length > 0 ? formSheets : activeProfile.sheets.map((s) => s.name);
      setSelectedSheets(new Set(defaultSet));
    }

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
  }, [activeProfile?.id, activeProfile?.lastUpdatedAt]);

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

  // Compute unfiltered preview pages only when structural/data inputs change
  // (display-only print options like margins/paperSize/orientation/header/footer no longer force a workbook re-render!)
  const renderCfgUsePrintSetup = config.useExcelPrintSetup !== false;
  const renderCfgAutoFillSlots = config.autoFillFormSlots;
  const renderCfgIncludeEmpty = config.includeEmptyRows;

  const sheetCacheRef = useRef<{
    wb: ArrayBuffer | null;
    profileId: string;
    recordsRef: PrintableApplicantRecord[];
    combine: boolean;
    printSetup: boolean;
    autoFill: boolean;
    includeEmpty: boolean;
    visualsRef: Record<string, WorkbookSheetVisuals>;
    targetRow?: number;
    selectedKeysRef?: Set<string>;
    lockedRefsRef?: Set<string>;
    excludedPdfRefsRef?: Set<string>;
    bySheet: Map<string, RenderedFormPage[]>;
  }>({
    wb: null,
    profileId: "",
    recordsRef: [],
    combine: false,
    printSetup: true,
    autoFill: true,
    includeEmpty: false,
    visualsRef: {},
    bySheet: new Map(),
  });

  const rawPreviewPages = useMemo(() => {
    if (!activeProfile || !workbookBuffer || selectedSheets.size === 0) return [];
    const orderedNames = activeProfile.sheets
      .map((s) => s.name)
      .filter((name) => selectedSheets.has(name));
    const renderConfig = {
      ...config,
      useExcelPrintSetup: renderCfgUsePrintSetup,
      autoFillFormSlots: renderCfgAutoFillSlots,
      includeEmptyRows: renderCfgIncludeEmpty,
    };
    try {
      // Preserve exact joint per-record routing uncached when multi-holder sheet routing is active
      if (sheetNamesByRecordId) {
        return renderWorkbookFormsPreview({
          profile: activeProfile,
          sourceBuffer: workbookBuffer,
          selectedSheetNames: orderedNames,
          sheetNamesByRecordId,
          records: activeRecords,
          combineJointRecords,
          config: renderConfig,
          visualsBySheet,
          targetRowOverride: effectiveTargetRow,
          selectedFieldKeys,
          lockedExcelCellRefs,
          excludedPdfCellRefs,
        });
      }

      const c = sheetCacheRef.current;
      const cacheValid =
        c.wb === workbookBuffer &&
        c.profileId === activeProfile.id &&
        c.recordsRef === activeRecords &&
        c.combine === combineJointRecords &&
        c.printSetup === renderCfgUsePrintSetup &&
        c.autoFill === renderCfgAutoFillSlots &&
        c.includeEmpty === renderCfgIncludeEmpty &&
        c.visualsRef === visualsBySheet &&
        c.targetRow === effectiveTargetRow &&
        c.selectedKeysRef === selectedFieldKeys &&
        c.lockedRefsRef === lockedExcelCellRefs &&
        c.excludedPdfRefsRef === excludedPdfCellRefs;

      if (!cacheValid) {
        c.wb = workbookBuffer;
        c.profileId = activeProfile.id;
        c.recordsRef = activeRecords;
        c.combine = combineJointRecords;
        c.printSetup = renderCfgUsePrintSetup;
        c.autoFill = renderCfgAutoFillSlots;
        c.includeEmpty = renderCfgIncludeEmpty;
        c.visualsRef = visualsBySheet;
        c.targetRow = effectiveTargetRow;
        c.selectedKeysRef = selectedFieldKeys;
        c.lockedRefsRef = lockedExcelCellRefs;
        c.excludedPdfRefsRef = excludedPdfCellRefs;
        c.bySheet = new Map();
      }

      const missingSheets = orderedNames.filter((name) => !c.bySheet.has(name));
      if (missingSheets.length > 0) {
        const rendered = renderWorkbookFormsPreview({
          profile: activeProfile,
          sourceBuffer: workbookBuffer,
          selectedSheetNames: missingSheets,
          records: activeRecords,
          combineJointRecords,
          config: renderConfig,
          visualsBySheet,
          targetRowOverride: effectiveTargetRow,
          selectedFieldKeys,
          lockedExcelCellRefs,
          excludedPdfCellRefs,
        });
        for (const name of missingSheets) {
          c.bySheet.set(name, []);
        }
        for (const page of rendered) {
          const list = c.bySheet.get(page.sheetName) ?? [];
          list.push(page);
          c.bySheet.set(page.sheetName, list);
        }
      }

      const merged: RenderedFormPage[] = [];
      let pageNum = 1;
      for (const name of orderedNames) {
        const list = c.bySheet.get(name);
        if (!list) continue;
        for (const p of list) {
          merged.push(p.pageNumber === pageNum ? p : { ...p, pageNumber: pageNum });
          pageNum += 1;
        }
      }
      return merged;
    } catch {
      return [];
    }
  }, [
    activeProfile,
    workbookBuffer,
    selectedSheets,
    sheetNamesByRecordId,
    activeRecords,
    combineJointRecords,
    renderCfgUsePrintSetup,
    renderCfgAutoFillSlots,
    renderCfgIncludeEmpty,
    visualsBySheet,
    effectiveTargetRow,
    selectedFieldKeys,
    lockedExcelCellRefs,
    excludedPdfCellRefs,
  ]);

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
  const deferredPages = useDeferredValue(allPages);
  const isPreviewUpdating = deferredPages !== allPages;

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
    setExportOverlayTitle(`Exporting ${pagesToExport.length}-page PDF`);
    setExportOverlayDetail("Formatting print layout and embedded Urdu/English fonts...");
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
    setExportOverlayTitle("Exporting filled Excel workbook");
    setExportOverlayDetail("Updating only checked Data sheet cells while keeping all form styles...");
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
    const isCurrentPdfRec = targetRec.id === "current-pdf";
    const filled = await fillWorkbookSurgically({
      profile: { ...activeProfile, formSheetsReadOnly: true, updateFormDirectSlots: false },
      sourceBuffer: workbookBuffer,
      extractedValues: targetRec.values,
      selectedFieldKeys: isCurrentPdfRec ? selectedFieldKeys : targetRec.selectedFieldKeys,
      mode: effectiveTargetRow ? "update" : "auto",
      targetRowOverride: effectiveTargetRow,
      allowFormSheetWrites: false,
      template: activeTemplate,
      customSynonyms,
      enableLabelValueCells: true,
      packetType,
      activeFormSheetNames: packetSheets,
      blockedMappings,
      lockedExcelCellRefs: isCurrentPdfRec ? lockedExcelCellRefs : targetRec.lockedExcelCellRefs,
      excludedPdfCellRefs: isCurrentPdfRec ? excludedPdfCellRefs : targetRec.excludedPdfCellRefs,
    });
    if (filled.updatedCells === 0 && targetRec) {
      setLoadError(
        `Warning: 0 cells were updated in "${activeProfile.masterSheetName}" for ${targetRec.customerName || targetRec.label}. Check that matching labels are checked on both Excel and PDF sides in Step 2.`
      );
    }
    return { buffer: filled.buffer, sheetNames };
  };

  const handleExportPdfViaExcel = async () => {
    if (!activeProfile || !workbookBuffer || pagesToExport.length === 0) return;
    if (!desktopApi?.exportPdfNativeExcel) return;
    setIsExporting(true);
    setExportOverlayTitle("Exporting PDF via Microsoft Excel");
    setExportOverlayDetail("Rendering exact Excel Print Areas, margins, and page breaks...");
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
    setExportOverlayTitle("Rendering Excel print preview");
    setExportOverlayDetail("Asking Microsoft Excel to generate an exact PDF preview...");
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
    setExportOverlayTitle(`Batch exporting ${activeRecords.length} PDF packets`);
    setExportOverlayDetail("Building filled Excel copies and rendering PDFs offline...");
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
    setExportOverlayTitle("Building Full Packet folder");
    setExportOverlayDetail("Packaging filled .xlsx workbook and printable form PDFs...");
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
        const rawBytes = new Uint8Array(workbookBuffer.slice(0));
        if (rawBytes.byteLength === 0) {
          throw new Error("Workbook buffer is empty — please reload the Excel workbook first.");
        }
        excelJobs.push({
          data: rawBytes,
          xlsxFileName: `${base}_Filled.xlsx`,
          pdfFileName: `${base}_Forms.pdf`,
          sheetNames: defaultSheetNames,
        });
      } else {
        const usedBases = new Set<string>();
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
          let baseName = `${personTag}${roleTag}`;
          if (usedBases.has(baseName.toLowerCase())) {
            let suffix = i + 1;
            while (usedBases.has(`${baseName}_${suffix}`.toLowerCase())) {
              suffix += 1;
            }
            baseName = `${baseName}_${suffix}`;
          }
          usedBases.add(baseName.toLowerCase());
          const jobBytes = new Uint8Array(buffer.slice(0));
          if (jobBytes.byteLength === 0) {
            throw new Error(`Filled Excel copy for "${personTag}" was empty.`);
          }
          excelJobs.push({
            data: jobBytes,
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
              const firstPs =
                config.useExcelPrintSetup !== false ? usePages[0]?.printSetup : undefined;
              return {
                html: buildPrintableDocumentHtml(usePages, config, activeProfile.fileName),
                pdfFileName: job.pdfFileName,
                paperSize: firstPs?.paperSize || config.paperSize,
                landscape: (firstPs?.orientation || config.orientation) === "landscape",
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
      className={`space-y-4 rounded-xl transition-colors ${isDraggingXlsx ? "ring-2 ring-[#0C6B41] ring-offset-2" : ""}`}
      onDragOver={(e) => {
        e.preventDefault();
        setIsDraggingXlsx(true);
      }}
      onDragLeave={(e) => {
        if (e.currentTarget === e.target) setIsDraggingXlsx(false);
      }}
      onDrop={handleDropXlsx}
    >
      {/* Top Command Bar — 3 Grouped Clusters: Workbook | Print & Copy | Export Packet & PDF */}
      <div className="sb-surface px-5 py-3.5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-3 min-w-0">
          <div className="w-9 h-9 rounded-xl bg-gradient-to-b from-[#EFF9F4] to-[#E1F3EA] border border-[#CBE7D8] text-[#0C6B41] flex items-center justify-center shrink-0">
            <Printer className="w-4.5 h-4.5" aria-hidden="true" />
          </div>
          <div className="min-w-0">
            <h2 className="text-[14px] font-semibold text-[#0F172A] tracking-tight">
              Forms &amp; PDF Preview
            </h2>
            <p className="text-xs text-[#64748B] truncate">
              Choose sheets, applicants, and print settings before exporting or printing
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
                className="sb-select max-w-[200px]"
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
                  title={`Delete saved workbook "${activeProfile.fileName}" from app memory (your original .xlsx file on disk is untouched)`}
                  aria-label="Delete saved workbook"
                  className="sb-icon-btn sb-icon-btn-danger"
                >
                  <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
              )}
            </div>
          )}

          <span className="sb-divider hidden sm:inline-block" aria-hidden="true" />

          <div className="sb-btn-group">
            <button
              type="button"
              onClick={handleExportSelectedXlsx}
              disabled={!workbookBuffer || isExporting}
              title="Export as Excel Filled Form — downloads a separate .xlsx file with the filled Data sheet while keeping form sheets, formulas, print areas, and logos 100% intact"
              className="text-[#0C6B41] font-semibold"
            >
              <FileSpreadsheet className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
              <span>Export as Excel Filled Form</span>
            </button>
            <button
              type="button"
              onClick={handlePrintSelected}
              disabled={pagesToExport.length === 0 || isExporting}
              title="Print Direct — sends the checked form pages directly to your printer using the exact Excel layout shown on screen"
            >
              <Printer className="w-3.5 h-3.5 text-[#334155]" aria-hidden="true" />
              <span>Print Direct ({pagesToExport.length})</span>
            </button>
            {desktopApi?.isElectron && (
              <button
                type="button"
                onClick={handleOpenInExcel}
                disabled={!workbookBuffer || isExporting}
                title="Open in Excel — opens the filled copy directly in Microsoft Excel (your original master file on disk stays untouched)"
                data-accent="true"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Open in Excel</span>
              </button>
            )}
          </div>

          <span className="sb-divider hidden md:inline-block" aria-hidden="true" />

          {desktopApi?.isElectron &&
            activeRecords.length >= 2 &&
            typeof desktopApi.exportBatchPdfsNativeExcel === "function" && (
              <button
                type="button"
                onClick={handleBatchExportPdfViaExcel}
                disabled={pagesToExport.length === 0 || isExporting}
                title="Batch export each selected applicant as its own separate .xlsx + native Excel PDF"
                className="sb-btn-soft sb-btn-compact"
              >
                <Users className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Batch ({activeRecords.length})</span>
              </button>
            )}
          <button
            type="button"
            onClick={handleExportFullPacketFolder}
            disabled={pagesToExport.length === 0 || isExporting || !workbookBuffer}
            title="Full Packet — export an organized folder containing filled .xlsx and PDFs together"
            className="sb-btn-soft sb-btn-compact"
          >
            <FolderDown className="w-3.5 h-3.5" aria-hidden="true" />
            <span>Full Packet</span>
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
                ? "Print as PDF via Microsoft Excel's native Print Areas"
                : "Print as PDF — save or print the checked preview pages as a crisp multi-page PDF document"
            }
            className="sb-btn-primary"
          >
            <Download className="w-3.5 h-3.5" aria-hidden="true" />
            <span>
              {isExporting
                ? "Preparing..."
                : `Print as PDF (${pagesToExport.length})`}
            </span>
          </button>
        </div>
      </div>

      {loadError && (
        <div className="px-4 py-2.5 text-xs text-[#991B1B] bg-[#FEF2F2] border border-[#FECACA] rounded-xl flex items-center justify-between gap-2">
          <span>{loadError}</span>
          <button
            type="button"
            onClick={() => setLoadError(null)}
            title="Close this error message."
            aria-label="Dismiss error"
            className="p-0.5 text-[#991B1B] hover:bg-[#FEE2E2] rounded shrink-0"
          >
            <X className="w-3.5 h-3.5" aria-hidden="true" />
          </button>
        </div>
      )}

      {statusNotice && (
        <div className="px-4 py-2.5 text-xs text-[#14532D] bg-[#EDF7F2] border border-[#CBEAD9] rounded-xl flex items-center justify-between gap-2">
          <div className="flex items-center gap-2 min-w-0">
            <Check className="w-4 h-4 shrink-0 text-[#0C6B41]" aria-hidden="true" />
            <span className="truncate" title={statusNotice}>{statusNotice}</span>
          </div>
          <button
            type="button"
            onClick={() => setStatusNotice(null)}
            title="Close this status notice."
            aria-label="Dismiss notice"
            className="p-0.5 text-[#14532D] hover:bg-[#DEF2E7] rounded shrink-0"
          >
            <X className="w-3.5 h-3.5" aria-hidden="true" />
          </button>
        </div>
      )}

      {!activeProfile ? (
        <div className="sb-surface px-8 py-14 text-center">
          <div className="w-12 h-12 mx-auto rounded-xl bg-gradient-to-b from-[#EFF9F4] to-[#E1F3EA] border border-[#CBE7D8] text-[#0C6B41] flex items-center justify-center">
            <FileSpreadsheet className="w-6 h-6" aria-hidden="true" />
          </div>
          <h3 className="mt-4 text-base font-semibold text-[#0F172A] tracking-tight">
            Load an Excel workbook to preview and export PDFs
          </h3>
          <p className="mt-1.5 text-xs text-[#64748B] max-w-md mx-auto leading-relaxed">
            Upload or drag &amp; drop your multi-sheet .xlsx file. SheetBridge keeps every form sheet read-only and preserves your exact Excel print style.
          </p>
          <div className="mt-6 grid grid-cols-1 sm:grid-cols-3 gap-3 max-w-xl mx-auto text-left">
            {[
              { step: "01", title: "Upload workbook", desc: "Drag & drop your multi-sheet .xlsx file" },
              { step: "02", title: "Pick forms & holder", desc: "Choose account preset or single/joint holders" },
              { step: "03", title: "Print or save PDF", desc: "Export packet PDF, filled .xlsx, or print directly" },
            ].map((s) => (
              <div key={s.step} className="p-3.5 rounded-lg border border-[#E2E8F0] bg-[#F8FAFC]">
                <span className="text-[10px] font-mono font-semibold text-[#0C6B41]">{s.step}</span>
                <p className="mt-1 text-xs font-semibold text-[#0F172A]">{s.title}</p>
                <p className="mt-0.5 text-[11px] text-[#64748B] leading-snug">{s.desc}</p>
              </div>
            ))}
          </div>
          <div className="mt-6 flex flex-wrap items-center justify-center gap-2.5">
            <button
              type="button"
              onClick={() => uploadRef.current?.click()}
              title="Browse for a multi-sheet .xlsx workbook containing your Master Data sheet and banking form sheets."
              className="sb-btn-primary sb-btn-primary-lg"
            >
              <Upload className="w-4 h-4" aria-hidden="true" />
              <span>Upload .xlsx workbook</span>
            </button>
          </div>
        </div>
      ) : (
        <>
        <div
          ref={formsSplitRef}
          className="relative flex flex-col lg:flex-row gap-3 lg:gap-0 items-start w-full"
        >
          {/* Full-panel crisp loader overlay during PDF / Batch / Excel export or native preview rendering */}
          {(isExporting || isGeneratingNativePreview) && (
            <div
              className="fixed inset-0 z-50 flex items-center justify-center bg-[#0F172A]/25 backdrop-blur-[1.5px] p-4 animate-fade-in"
              role="status"
              aria-live="polite"
            >
              <div className="w-full max-w-[400px] bg-white border border-[#CBD5E1] rounded-xl px-6 py-5 shadow-[0_20px_50px_-20px_rgba(15,23,42,0.35)] space-y-3">
                <div className="flex items-start gap-3.5">
                  <Loader2 className="w-5 h-5 text-[#0C6B41] animate-spin shrink-0 mt-0.5" aria-hidden="true" />
                  <div className="min-w-0 space-y-1">
                    <p className="text-sm font-semibold text-[#0F172A]">
                      {exportOverlayTitle}
                    </p>
                    <p className="text-xs text-[#64748B] leading-snug">
                      {exportOverlayDetail || statusNotice || "Please wait — working offline on this device."}
                    </p>
                  </div>
                </div>
                <div className="h-1.5 w-full bg-[#E2E8F0] rounded-full overflow-hidden">
                  <div className="h-full w-2/3 bg-[#0C6B41] rounded-full animate-pulse" />
                </div>
                <p className="text-[11px] text-[#94A3B8]">
                  Working offline on this device · Please keep this window open
                </p>
              </div>
            </div>
          )}

          {/* Left Tabbed Inspector Card */}
          {!(formsLeftCollapsed && isFormsDesktop) && (
          <div
            className="w-full bg-white border border-[#E2E8F0] rounded-xl overflow-hidden shrink-0"
            style={isFormsDesktop ? { width: `${formsLayout.leftPct}%` } : undefined}
          >
            {/* 3-Tab Switcher */}
            <div className="p-2 border-b border-[#E2E8F0] bg-[#F8FAFC]">
              <div className="grid grid-cols-3 gap-1 p-0.5 bg-[#E2E8F0]/60 rounded-lg" role="tablist" aria-label="PDF setup panels">
                {([
                  { id: "forms", label: `Forms (${selectedSheets.size})`, tip: "Choose Account Packet Preset and which Excel form sheets to include in the PDF" },
                  { id: "applicants", label: `Holders (${selectedRecordIds.size})`, tip: "Select one or multiple applicants, configure Joint / Dependent roles, and quick-edit values" },
                  { id: "print", label: "Print", tip: "Choose Built-in PDF or Microsoft Excel engine, paper size, page range, and layout options" },
                ] as const).map((t) => {
                  const active = inspectorTab === t.id;
                  return (
                    <button
                      key={t.id}
                      type="button"
                      role="tab"
                      aria-selected={active}
                      onClick={() => setInspectorTab(t.id)}
                      title={t.tip}
                      className={`px-2 py-1.5 text-[11px] font-medium rounded-md transition-colors whitespace-nowrap ${
                        active
                          ? "bg-white text-[#0F172A] shadow-sm"
                          : "text-[#475569] hover:text-[#0F172A]"
                      }`}
                    >
                      {t.label}
                    </button>
                  );
                })}
              </div>
            </div>

            {/* TAB 1: FORMS & PACKET PRESET */}
            {inspectorTab === "forms" && (
              <div>
                <div className="p-4 border-b border-[#E2E8F0] space-y-3">
                  <div className="space-y-1.5">
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-[11px] font-semibold text-[#0F172A]">
                        Account Packet Preset
                      </span>
                      <button
                        type="button"
                        onClick={handleAutoDetectPacket}
                        className="text-[11px] font-medium text-[#0C6B41] hover:underline"
                        title="Auto-detect account type and Current/Saving KFS from extracted PDF fields"
                      >
                        Auto-detect
                      </button>
                    </div>
                    <select
                      value={usePacketRules ? packetType : "custom"}
                      onChange={(e) => {
                        const val = e.target.value;
                        if (val === "custom") setUsePacketRules(false);
                        else applyPacketSelection(val as AccountPacketType);
                      }}
                      aria-label="Account packet preset"
                      className="w-full px-3 py-2 text-xs font-medium text-[#0F172A] bg-[#F8FAFC] border border-[#CBD5E1] rounded-lg focus:outline-none focus:border-[#0C6B41]"
                    >
                      <option value="asaan">Asaan Account</option>
                      <option value="business">Business / Self-Employed</option>
                      <option value="salaried">Salaried / Govt</option>
                      <option value="remittance">Home Remittance</option>
                      <option value="joint-minor-eos">Joint Minor (Either / Survivor)</option>
                      <option value="custom">Custom manual selection</option>
                    </select>
                  </div>

                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <span className="text-[11px] text-[#64748B]">KFS variant</span>
                    <div className="inline-flex items-center gap-0.5 p-0.5 bg-[#F1F5F9] rounded-lg">
                      {(["auto", "current", "saving"] as const).map((cat) => {
                        const active = accountCategory === cat;
                        return (
                          <button
                            key={cat}
                            type="button"
                            onClick={() => applyPacketSelection(packetType, cat, packetFlags)}
                            title={
                              cat === "auto"
                                ? "Detect Current or Saving Key Fact Statement (KFS) sheet automatically from extracted PDF data."
                                : cat === "current"
                                ? "Include the Current Account KFS form sheet in this packet."
                                : "Include the Saving Account KFS form sheet in this packet."
                            }
                            className={`px-2 py-1 text-[11px] font-medium rounded-md transition-colors ${
                              active
                                ? "bg-white text-[#0C6B41] shadow-sm"
                                : "text-[#475569] hover:text-[#0F172A]"
                            }`}
                          >
                            {cat === "auto"
                              ? `Auto (${resolvedPacket?.effectiveCategory === "saving" ? "Sav" : "Cur"})`
                              : cat === "current"
                              ? "Current"
                              : "Saving"}
                          </button>
                        );
                      })}
                    </div>
                  </div>

                  {packetType === "joint-minor-eos" && (
                    <div className="flex flex-wrap items-center justify-between gap-2">
                      <span className="text-[11px] text-[#64748B]">Provider</span>
                      <div className="inline-flex items-center gap-0.5 p-0.5 bg-[#F1F5F9] rounded-lg">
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
                            title={
                              val === "auto"
                                ? "Auto-detect whether the guardian/funds provider is Business or Salaried."
                                : val === "yes"
                                ? "Use Business / Self-Employed supporting forms for the guardian."
                                : "Use Salaried / Govt supporting forms for the guardian."
                            }
                            className={`px-2 py-1 text-[11px] font-medium rounded-md transition-colors ${
                              packetFlags.providerIsBusiness === val
                                ? "bg-white text-[#0C6B41] shadow-sm"
                                : "text-[#475569] hover:text-[#0F172A]"
                            }`}
                          >
                            {lbl}
                          </button>
                        ))}
                      </div>
                    </div>
                  )}

                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      onClick={() =>
                        applyPacketSelection(packetType, accountCategory, {
                          ...packetFlags,
                          signDiffer: !packetFlags.signDiffer,
                        })
                      }
                      aria-pressed={packetFlags.signDiffer}
                      title="Include the Signature Difference undertaking form in this packet."
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-medium rounded-lg border transition-colors ${
                        packetFlags.signDiffer
                          ? "bg-[#EDF7F2] text-[#0C6B41] border-[#CBEAD9]"
                          : "bg-white text-[#475569] border-[#E2E8F0] hover:bg-[#F8FAFC]"
                      }`}
                    >
                      {packetFlags.signDiffer && <Check className="w-3 h-3 shrink-0" aria-hidden="true" />}
                      Sign Differ
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        applyPacketSelection(packetType, accountCategory, {
                          ...packetFlags,
                          naSignDeclaration: !packetFlags.naSignDeclaration,
                        })
                      }
                      aria-pressed={packetFlags.naSignDeclaration}
                      title="Include the N/A Signature Declaration form in this packet."
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-medium rounded-lg border transition-colors ${
                        packetFlags.naSignDeclaration
                          ? "bg-[#EDF7F2] text-[#0C6B41] border-[#CBEAD9]"
                          : "bg-white text-[#475569] border-[#E2E8F0] hover:bg-[#F8FAFC]"
                      }`}
                    >
                      {packetFlags.naSignDeclaration && <Check className="w-3 h-3 shrink-0" aria-hidden="true" />}
                      N/A Sign Decl.
                    </button>
                  </div>

                  {usePacketRules && resolvedPacket && (
                    <div className="flex items-center justify-between pt-1 text-[11px]">
                      <button
                        type="button"
                        onClick={() => setShowPacketEditor((v) => !v)}
                        className="inline-flex items-center gap-1 text-[#334155] font-medium hover:text-[#0C6B41]"
                        title="Include or exclude specific Excel forms for this account type"
                      >
                        <SlidersHorizontal className="w-3 h-3" aria-hidden="true" />
                        {showPacketEditor ? "Done editing" : "Edit preset forms"}
                      </button>
                      <button
                        type="button"
                        onClick={() => setShowPacketChecklist((v) => !v)}
                        title="Show or hide which required forms for this account packet preset were matched inside your workbook."
                        className="inline-flex items-center gap-0.5 text-[#0C6B41] font-medium hover:underline tabular-nums"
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

                  {usePacketRules && showPacketEditor && resolvedPacket && (
                    <div className="pt-2.5 border-t border-[#E2E8F0] space-y-2 text-[11px]">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <span className="font-semibold text-[#0F172A]">
                          Rules for {ACCOUNT_PACKET_LABELS[packetType]}
                        </span>
                        <div className="flex items-center gap-2">
                          <button
                            type="button"
                            onClick={handleSaveCurrentTicksToPacket}
                            className="text-[#0C6B41] font-medium hover:underline"
                            title="Save the checked sheets below as this account type's custom form list"
                          >
                            Save current
                          </button>
                          {packetOverrides[packetType] && (
                            <button
                              type="button"
                              onClick={handleResetPacketOverride}
                              className="inline-flex items-center gap-0.5 text-[#92400E] font-medium hover:underline"
                              title="Remove custom include/exclude overrides for this account type"
                            >
                              <RotateCcw className="w-3 h-3" aria-hidden="true" />
                              Reset
                            </button>
                          )}
                        </div>
                      </div>
                      <div className="max-h-44 overflow-y-auto divide-y divide-[#F1F5F9] bg-white border border-[#E2E8F0] rounded-lg">
                        {formSheetNames.length === 0 ? (
                          <div className="px-3 py-2 text-[#64748B]">No form sheets found in workbook.</div>
                        ) : (
                          formSheetNames.map((sheetName) => {
                            const isDefault = resolvedPacket.defaultSelectedSheets.has(sheetName);
                            const isIncluded = resolvedPacket.allSelectedSheets.has(sheetName);
                            const isCustomAdded = isIncluded && !isDefault;
                            const isCustomExcluded = !isIncluded && isDefault;
                            return (
                              <button
                                key={sheetName}
                                type="button"
                                onClick={() => handleToggleSheetInPacket(sheetName, !isIncluded)}
                                title={`Toggle whether "${sheetName}" is included in the ${ACCOUNT_PACKET_LABELS[packetType]} preset.`}
                                className="w-full flex items-center gap-2 px-2.5 py-1.5 text-left hover:bg-[#F8FAFC] transition-colors"
                              >
                                <span
                                  className={`w-4 h-4 rounded-full shrink-0 flex items-center justify-center border transition-colors ${
                                    isIncluded
                                      ? "bg-[#0C6B41] border-[#0C6B41] text-white"
                                      : "bg-white border-[#CBD5E1]"
                                  }`}
                                  aria-hidden="true"
                                >
                                  {isIncluded && <Check className="w-2.5 h-2.5 stroke-[3]" />}
                                </span>
                                <span
                                  className={`truncate flex-1 ${
                                    isCustomExcluded
                                      ? "line-through text-[#94A3B8]"
                                      : isIncluded
                                      ? "text-[#0F172A] font-medium"
                                      : "text-[#64748B]"
                                  }`}
                                >
                                  {sheetName}
                                </span>
                                {isCustomAdded && (
                                  <span className="text-[10px] font-medium text-[#0C6B41] shrink-0">Added</span>
                                )}
                                {isCustomExcluded && (
                                  <span className="text-[10px] font-medium text-[#B45309] shrink-0">Excluded</span>
                                )}
                                {isDefault && !isCustomExcluded && (
                                  <span className="text-[10px] text-[#94A3B8] shrink-0">Default</span>
                                )}
                              </button>
                            );
                          })
                        )}
                      </div>
                    </div>
                  )}

                  {usePacketRules && showPacketChecklist && resolvedPacket && (
                    <div className="pt-2 border-t border-[#E2E8F0] space-y-1 max-h-40 overflow-y-auto text-[11px]">
                      <p className="text-[#64748B] font-medium">
                        {ACCOUNT_PACKET_LABELS[packetType]} ·{" "}
                        {resolvedPacket.effectiveCategory === "saving" ? "Saving" : "Current"}
                        {packetType === "joint-minor-eos"
                          ? ` · Provider: ${resolvedPacket.effectiveProviderIsBusiness ? "Business" : "Salaried"}`
                          : ""}
                      </p>
                      {resolvedPacket.checklist.map((item) => (
                        <div key={item.id} className="flex items-center justify-between gap-2">
                          <span className={item.found ? "text-[#0C6B41]" : "text-[#B45309]"}>
                            {item.found ? "✓" : "○"} {item.label}
                          </span>
                          <span className="text-[#64748B] truncate max-w-[110px]">
                            {item.found ? item.matchedSheets.join(", ") : "missing"}
                          </span>
                        </div>
                      ))}
                    </div>
                  )}
                </div>

                {/* Sheet List */}
                <div className="px-4 py-2.5 bg-[#F8FAFC] border-b border-[#E2E8F0] flex items-center justify-between text-[11px]">
                  <span className="font-semibold text-[#0F172A] tabular-nums">
                    Workbook sheets ({selectedSheets.size}/{activeProfile.sheets.length})
                  </span>
                  <div className="flex items-center gap-2.5">
                    <button
                      type="button"
                      onClick={() => {
                        setUsePacketRules(false);
                        setSelectedSheets(
                          new Set(activeProfile.sheets.filter((s) => s.role === "form").map((s) => s.name))
                        );
                      }}
                      title="Check only the printable form sheets and skip the Master Data sheet."
                      className="text-[#0C6B41] font-medium hover:underline"
                    >
                      Forms
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        setUsePacketRules(false);
                        setSelectedSheets(new Set(activeProfile.sheets.map((s) => s.name)));
                      }}
                      title="Check every sheet in the workbook including Master Data for preview and export."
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
                      title="Uncheck all sheets so you can pick only specific forms manually."
                      className="text-[#64748B] hover:underline"
                    >
                      None
                    </button>
                  </div>
                </div>

                <div className="divide-y divide-[#F1F5F9] max-h-[420px] overflow-y-auto">
                  {activeProfile.sheets.map((sheet) => {
                    const checked = selectedSheets.has(sheet.name);
                    const fields = sheetFieldsMap.get(sheet.name) || [];
                    const excludedSet = excludedFieldsBySheet[sheet.name];
                    const excludedCount = excludedSet ? [...excludedSet].filter((id) => fields.some((f) => f.id === id)).length : 0;
                    const keptCount = Math.max(0, fields.length - excludedCount);
                    const isExpanded = expandedFieldSheet === sheet.name && checked;

                    return (
                      <div key={sheet.name} className={`transition-colors ${checked ? "bg-white" : "bg-[#F8FAFC]/50"}`}>
                        <div className="px-4 py-2.5 flex items-center justify-between gap-2 text-xs">
                          <button
                            type="button"
                            onClick={() => toggleSheet(sheet.name)}
                            aria-pressed={checked}
                            title={checked ? `Exclude "${sheet.name}" from PDF preview and export.` : `Include "${sheet.name}" in PDF preview and export.`}
                            className="flex items-center gap-2.5 min-w-0 flex-1 text-left"
                          >
                            <span
                              className={`w-[18px] h-[18px] rounded-full shrink-0 flex items-center justify-center border transition-colors ${
                                checked
                                  ? "bg-[#0C6B41] border-[#0C6B41] text-white"
                                  : "bg-white border-[#CBD5E1] hover:border-[#0C6B41]"
                              }`}
                              aria-hidden="true"
                            >
                              {checked && <Check className="w-3 h-3 stroke-[2.75]" />}
                            </span>
                            <span className={`truncate ${checked ? "font-medium text-[#0F172A]" : "text-[#64748B]"}`}>
                              {sheet.name}
                            </span>
                          </button>

                          <div className="flex items-center gap-1.5 shrink-0">
                            {sheet.name !== activeProfile.masterSheetName && (
                              <span
                                title="Read-only form sheet — never modified in Excel"
                                className="text-[#94A3B8]"
                              >
                                <Lock className="w-3 h-3" aria-hidden="true" />
                              </span>
                            )}
                            {checked && fields.length > 0 && (
                              <button
                                type="button"
                                onClick={() => setExpandedFieldSheet(isExpanded ? null : sheet.name)}
                                title={isExpanded ? "Hide individual field toggles for this form sheet." : "Choose which specific extracted fields to show or hide in this sheet's PDF preview."}
                                className="inline-flex items-center gap-0.5 text-[11px] font-medium text-[#475569] hover:text-[#0C6B41] tabular-nums"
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
                          <div className="px-4 pb-3 space-y-1.5">
                            <div className="flex items-center justify-between text-[11px] text-[#64748B]">
                              <span>Visible overlay fields</span>
                              <div className="flex items-center gap-2">
                                <button
                                  type="button"
                                  onClick={() => setSheetFieldsMode(sheet.name, "all")}
                                  title="Include every mapped field on this form sheet's PDF output."
                                  className="text-[#0C6B41] font-medium hover:underline"
                                >
                                  All
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setSheetFieldsMode(sheet.name, "filled")}
                                  title="Include only fields that have extracted values (hide blank ones) on this sheet's PDF output."
                                  className="text-[#334155] hover:underline"
                                >
                                  Filled
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setSheetFieldsMode(sheet.name, "none")}
                                  title="Hide all overlay fields on this sheet to print the blank Excel layout as-is."
                                  className="text-[#64748B] hover:underline"
                                >
                                  None
                                </button>
                              </div>
                            </div>
                            <div className="max-h-44 overflow-y-auto divide-y divide-[#F1F5F9] border border-[#E2E8F0] rounded-lg bg-[#F8FAFC]">
                              {fields.map((f) => {
                                const isKept = !excludedSet?.has(f.id);
                                return (
                                  <button
                                    key={f.id}
                                    type="button"
                                    onClick={() => toggleSheetField(sheet.name, f.id)}
                                    title={isKept ? `Hide "${f.label}" from this sheet's PDF preview.` : `Show "${f.label}" on this sheet's PDF preview.`}
                                    className="w-full px-2.5 py-1.5 flex items-center justify-between gap-2 text-[11px] text-left hover:bg-white transition-colors"
                                  >
                                    <span className="flex items-center gap-2 min-w-0">
                                      <span
                                        className={`w-3.5 h-3.5 rounded-full shrink-0 flex items-center justify-center border ${
                                          isKept
                                            ? "bg-[#0C6B41] border-[#0C6B41] text-white"
                                            : "bg-white border-[#CBD5E1]"
                                        }`}
                                        aria-hidden="true"
                                      >
                                        {isKept && <Check className="w-2.5 h-2.5 stroke-[3]" />}
                                      </span>
                                      <span className={`truncate font-medium ${isKept ? "text-[#0F172A]" : "text-[#94A3B8]"}`}>
                                        {f.label}
                                      </span>
                                    </span>
                                    <span
                                      dir="auto"
                                      className={`truncate max-w-[92px] text-[10px] font-mono ${
                                        f.value.trim() ? "text-[#0C6B41]" : "text-[#94A3B8] italic"
                                      }`}
                                    >
                                      {f.value.trim() || "(blank)"}
                                    </span>
                                  </button>
                                );
                              })}
                            </div>
                          </div>
                        )}
                      </div>
                    );
                  })}
                </div>
                <div className="px-4 py-2.5 border-t border-[#E2E8F0] bg-[#F8FAFC] text-[11px] text-[#64748B] flex items-center gap-1.5">
                  <Lock className="w-3 h-3 shrink-0 text-[#0C6B41]" aria-hidden="true" />
                  <span>Original form sheets stay read-only in Excel.</span>
                </div>
              </div>
            )}

            {/* TAB 2: APPLICANTS / HOLDERS */}
            {inspectorTab === "applicants" && (
              <div>
                <div className="px-4 py-2.5 bg-[#F8FAFC] border-b border-[#E2E8F0] flex items-center justify-between gap-2 text-[11px]">
                  <span className="font-semibold text-[#0F172A]">
                    Loaded applicants ({availableRecords.length})
                  </span>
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
                        title={
                          selectedRecordIds.size === availableRecords.length
                            ? "Keep only the first customer record selected."
                            : "Select all loaded customer records for batch or joint packet preview and export."
                        }
                        className="text-[#0C6B41] font-medium hover:underline"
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
                        className="text-[#DC2626] font-medium hover:underline"
                        title="Delete all loaded customer records so data never mixes"
                      >
                        Clear all
                      </button>
                    )}
                  </div>
                </div>

                {availableRecords.length === 0 ? (
                  <p className="px-4 py-8 text-xs text-[#64748B] text-center">
                    No extracted PDF or Master Sheet records yet. Previewing workbook defaults.
                  </p>
                ) : (
                  <>
                    <div className="divide-y divide-[#F1F5F9] max-h-60 overflow-y-auto">
                      {availableRecords.map((rec) => {
                        const checked = selectedRecordIds.has(rec.id);
                        const canDelete =
                          (rec.id === "current-pdf" && Boolean(onClearCurrentPdf)) ||
                          (rec.id.startsWith("batch-") && Boolean(onDeleteBatchItem)) ||
                          (rec.id.startsWith("row-") && Boolean(onDeleteMasterRow));
                        return (
                          <div
                            key={rec.id}
                            className={`px-4 py-2.5 flex items-center gap-2.5 text-xs transition-colors ${
                              checked ? "bg-[#EDF7F2]/50" : "hover:bg-[#F8FAFC]"
                            }`}
                          >
                            <button
                              type="button"
                              onClick={() => toggleRecord(rec.id)}
                              aria-pressed={checked}
                              title={checked ? `Deselect "${rec.label}" from PDF preview and export.` : `Select "${rec.label}" for PDF preview and export.`}
                              className="flex items-center gap-2.5 flex-1 min-w-0 text-left"
                            >
                              <span
                                className={`w-[18px] h-[18px] rounded-full shrink-0 flex items-center justify-center border transition-colors ${
                                  checked
                                    ? "bg-[#0C6B41] border-[#0C6B41] text-white"
                                    : "bg-white border-[#CBD5E1]"
                                }`}
                                aria-hidden="true"
                              >
                                {checked && <Check className="w-3 h-3 stroke-[2.75]" />}
                              </span>
                              <div className="min-w-0 flex-1">
                                <p dir="auto" className="font-medium text-[#0F172A] truncate">
                                  {rec.label}
                                </p>
                                <p className="text-[11px] text-[#64748B] truncate">
                                  {rec.role} · {rec.sourceFile}
                                </p>
                              </div>
                            </button>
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

                    <div className="p-4 border-t border-[#E2E8F0] space-y-3 bg-[#F8FAFC]/70">
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-[11px] font-semibold text-[#0F172A]">
                          Packet Mode
                        </span>
                        {jointPacketMode !== "single" && rawSelectedRecords.length >= 2 && (
                          <button
                            type="button"
                            onClick={handleSwapJointRoles}
                            title="Switch which applicant is treated as the income/funds provider and which is the dependent or minor."
                            className="inline-flex items-center gap-1 text-[11px] font-medium text-[#0C6B41] hover:underline"
                          >
                            <ArrowLeftRight className="w-3 h-3" aria-hidden="true" />
                            Swap Roles
                          </button>
                        )}
                      </div>
                      <div className="grid grid-cols-3 gap-1 p-0.5 bg-[#E2E8F0]/60 rounded-lg text-[11px] font-medium">
                        {([
                          ["single", "Single"],
                          ["joint-dependent", "Joint"],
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
                            title={
                              mode === "single"
                                ? "Generate an independent form packet for each selected customer."
                                : mode === "joint-dependent"
                                ? "Keep one shared Account Title across both holders while assigning Provider and Dependent roles."
                                : "Use Joint Minor (Either or Survivor) rules with Guardian and Minor roles."
                            }
                            className={`px-2 py-1.5 rounded-md transition-colors ${
                              jointPacketMode === mode
                                ? "bg-white text-[#0C6B41] shadow-sm"
                                : "text-[#475569] hover:text-[#0F172A]"
                            }`}
                          >
                            {label}
                          </button>
                        ))}
                      </div>

                      {jointPacketMode !== "single" ? (
                        <div className="space-y-2 text-[11px]">
                          <label className="block space-y-1">
                            <span className="text-[11px] text-[#64748B] block">
                              Shared Account Title
                            </span>
                            <input
                              type="text"
                              dir="auto"
                              value={sharedAccountTitle}
                              onChange={(e) => setSharedAccountTitle(e.target.value)}
                              placeholder="e.g. Ali Raza & Sara Ali"
                              className="w-full px-2.5 py-1.5 text-xs bg-white border border-[#CBD5E1] rounded-lg focus:outline-none focus:border-[#0C6B41]"
                            />
                          </label>
                          <div className="space-y-1.5">
                            {activeRecords.map((rec) => {
                              const isDep = Boolean(rec.incomeStatus?.isDependent);
                              return (
                                <div
                                  key={rec.id}
                                  className="px-2.5 py-2 bg-white border border-[#E2E8F0] rounded-lg flex items-center justify-between gap-2"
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
                                    className={`text-[10px] font-semibold shrink-0 ${
                                      isDep ? "text-[#B45309]" : "text-[#0C6B41]"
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
                          <p className="text-[11px] text-[#64748B] leading-snug">
                            Creates {activeRecords.length} separate packets sharing the same Account Title.
                          </p>
                        </div>
                      ) : (
                        <button
                          type="button"
                          onClick={() => setCombineJointRecords((v) => !v)}
                          aria-pressed={combineJointRecords}
                          title="Combine selected joint holders into one shared packet, mapping Joint/2nd Applicant labels automatically."
                          className={`w-full flex items-center gap-2.5 px-3 py-2 text-left text-[11px] rounded-lg border transition-colors ${
                            combineJointRecords
                              ? "bg-[#EDF7F2] text-[#0C6B41] border-[#CBEAD9]"
                              : "bg-white text-[#475569] border-[#E2E8F0] hover:bg-[#F8FAFC]"
                          }`}
                        >
                          <span
                            className={`w-4 h-4 rounded-full shrink-0 flex items-center justify-center border ${
                              combineJointRecords
                                ? "bg-[#0C6B41] border-[#0C6B41] text-white"
                                : "bg-white border-[#CBD5E1]"
                            }`}
                            aria-hidden="true"
                          >
                            {combineJointRecords && <Check className="w-2.5 h-2.5 stroke-[3]" />}
                          </span>
                          <span>Combine selected holders into 1 shared packet</span>
                        </button>
                      )}
                    </div>

                    {onUpdateRecordField && activeTemplate && rawSelectedRecords[0] && (
                      <div className="border-t border-[#E2E8F0] bg-white">
                        <button
                          type="button"
                          onClick={() => setShowQuickEdit((v) => !v)}
                          title="Expand or collapse inline editing for this customer's fields. Edits update the preview, .xlsx, and PDF immediately."
                          className="w-full px-4 py-2.5 flex items-center justify-between text-xs font-medium text-[#334155] hover:text-[#0C6B41]"
                        >
                          <span className="inline-flex items-center gap-1.5 truncate">
                            <Pencil className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                            Quick edit: {rawSelectedRecords[0].customerName || rawSelectedRecords[0].label}
                          </span>
                          {showQuickEdit ? (
                            <ChevronUp className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                          ) : (
                            <ChevronDown className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                          )}
                        </button>
                        {showQuickEdit && (
                          <div className="px-4 pb-3.5 space-y-2 border-t border-[#F1F5F9]">
                            <div className="pt-2.5 flex items-center justify-between text-[11px] text-[#64748B]">
                              <span>Live sync to preview &amp; PDF</span>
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
                                className="inline-flex items-center gap-1 text-[#0C6B41] font-medium hover:underline"
                                title="Standardize CNIC dashes, uppercase names/addresses, DD-MM-YYYY dates, and 03... mobile numbers on this record."
                              >
                                <Wand2 className="w-3 h-3" aria-hidden="true" />
                                Clean format
                              </button>
                            </div>
                            <div className="max-h-56 overflow-y-auto space-y-2 pr-1">
                              {activeTemplate.fields.map((f) => {
                                const rec = rawSelectedRecords[0];
                                const val = rec.values[f.key] ?? "";
                                return (
                                  <label key={f.id} className="block space-y-0.5 text-[11px]">
                                    <span className="text-[#64748B] truncate block">{f.label}</span>
                                    <input
                                      type="text"
                                      dir="auto"
                                      value={val}
                                      onChange={(e) => onUpdateRecordField(rec.id, f.key, e.target.value)}
                                      className="w-full px-2.5 py-1.5 text-xs text-[#0F172A] bg-[#F8FAFC] border border-[#CBD5E1] rounded-lg focus:outline-none focus:border-[#0C6B41] focus:bg-white"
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
            )}

            {/* TAB 3: PAGE & PRINT SETTINGS */}
            {inspectorTab === "print" && (
              <div className="p-4 space-y-4">
                <div className="space-y-1.5">
                  <div className="flex items-center justify-between gap-2 text-[11px]">
                    <span className="font-semibold text-[#0F172A]">PDF Export Engine</span>
                    <span className="text-[#64748B]">
                      {desktopApi?.isElectron
                        ? hasNativeExcel
                          ? "Excel ready"
                          : "Windows Excel"
                        : "Built-in active"}
                    </span>
                  </div>
                  <div className="grid grid-cols-2 gap-1 p-0.5 bg-[#E2E8F0]/60 rounded-lg">
                    <button
                      type="button"
                      onClick={() => setPdfEngine("builtin")}
                      title="Generate PDFs directly inside the app matching Live Preview and Print (works on any device without Excel installed)."
                      className={`px-2 py-1.5 rounded-md text-[11px] font-medium text-center transition-colors ${
                        pdfEngine === "builtin"
                          ? "bg-white text-[#0C6B41] shadow-sm"
                          : "text-[#475569] hover:text-[#0F172A]"
                      }`}
                    >
                      Built-in PDF
                    </button>
                    <button
                      type="button"
                      onClick={() => setPdfEngine("excel")}
                      title="In the Windows Desktop app, run Microsoft Excel silently in the background to export exact native Print Areas, page breaks, fonts, and logos."
                      className={`px-2 py-1.5 rounded-md text-[11px] font-medium text-center transition-colors ${
                        pdfEngine === "excel"
                          ? "bg-white text-[#0C6B41] shadow-sm"
                          : "text-[#475569] hover:text-[#0F172A]"
                      }`}
                    >
                      Excel Engine
                    </button>
                  </div>
                  <p className="text-[11px] text-[#64748B] leading-snug">
                    {pdfEngine === "excel"
                      ? desktopApi?.isElectron
                        ? "Runs Microsoft Excel silently for exact native Print Areas and logos."
                        : "Available in Windows Desktop app when Excel is installed."
                      : "Matches Live Preview and direct Print identically on every device."}
                  </p>
                </div>

                <div className="grid grid-cols-3 gap-2 text-xs">
                  <label className="space-y-1">
                    <span className="text-[11px] text-[#64748B] block">Paper</span>
                    <select
                      value={config.paperSize}
                      onChange={(e) =>
                        setConfig({ ...config, paperSize: e.target.value as FormPrintConfig["paperSize"] })
                      }
                      className="w-full px-2 py-1.5 bg-[#F8FAFC] border border-[#CBD5E1] rounded-lg focus:outline-none focus:border-[#0C6B41]"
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
                      className="w-full px-2 py-1.5 bg-[#F8FAFC] border border-[#CBD5E1] rounded-lg focus:outline-none focus:border-[#0C6B41]"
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
                      className="w-full px-2 py-1.5 bg-[#F8FAFC] border border-[#CBD5E1] rounded-lg focus:outline-none focus:border-[#0C6B41]"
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
                      Page range
                    </span>
                    <input
                      type="text"
                      value={config.pageRange}
                      onChange={(e) => setConfig({ ...config, pageRange: e.target.value })}
                      placeholder="All (e.g. 1, 3-4)"
                      className="w-full px-2.5 py-1.5 font-mono text-xs bg-[#F8FAFC] border border-[#CBD5E1] rounded-lg focus:outline-none focus:border-[#0C6B41]"
                    />
                  </label>
                  <label className="block space-y-1" title="When Excel forms point to a fixed row like =Data!B2, enter 2 to overwrite that exact row in the exported copy">
                    <span className="text-[11px] text-[#64748B] block">
                      Data row{detectedSourceRow ? ` (#${detectedSourceRow})` : ""}
                    </span>
                    <input
                      type="number"
                      min={activeProfile ? activeProfile.headerRow + 1 : 2}
                      value={targetRowInput}
                      onChange={(e) => setTargetRowInput(e.target.value)}
                      placeholder={detectedSourceRow ? `Auto (${detectedSourceRow})` : "Auto"}
                      className="w-full px-2.5 py-1.5 font-mono text-xs bg-[#F8FAFC] border border-[#CBD5E1] rounded-lg focus:outline-none focus:border-[#0C6B41]"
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
                    className="w-full px-2.5 py-1.5 text-xs bg-[#F8FAFC] border border-[#CBD5E1] rounded-lg focus:outline-none focus:border-[#0C6B41]"
                  />
                </label>

                <div className="space-y-1.5 pt-2 border-t border-[#E2E8F0]">
                  {([
                    {
                      active: config.useExcelPrintSetup !== false,
                      label: "Use each sheet's exact Excel print style",
                      tip: "Apply paper size, orientation, margins, and print area saved inside the uploaded Excel file.",
                      toggle: () => setConfig({ ...config, useExcelPrintSetup: config.useExcelPrintSetup === false }),
                    },
                    {
                      active: config.autoFillFormSlots,
                      label: "Overlay extracted PDF data on preview",
                      tip: "Display extracted PDF values on blank form cells in PDF preview only — never edits Excel.",
                      toggle: () => setConfig({ ...config, autoFillFormSlots: !config.autoFillFormSlots }),
                    },
                    {
                      active: config.fitToWidth,
                      label: "Fit columns to page width",
                      tip: "Scale wide Excel sheets down smoothly so every column fits on a single printed page.",
                      toggle: () => setConfig({ ...config, fitToWidth: !config.fitToWidth }),
                    },
                    {
                      active: config.showGridlines,
                      label: "Show cell borders & gridlines",
                      tip: "Draw visible cell borders and gridlines in the built-in PDF preview and print output.",
                      toggle: () => setConfig({ ...config, showGridlines: !config.showGridlines }),
                    },
                    {
                      active: config.showHeaderFooter,
                      label: "Include sheet header & page footer",
                      tip: "Print the sheet title header and page number footer on every generated page.",
                      toggle: () => setConfig({ ...config, showHeaderFooter: !config.showHeaderFooter }),
                    },
                  ] as const).map((opt) => (
                    <button
                      key={opt.label}
                      type="button"
                      onClick={opt.toggle}
                      aria-pressed={opt.active}
                      title={opt.tip}
                      className={`w-full flex items-center gap-2.5 px-3 py-2 text-left text-xs rounded-lg border transition-colors ${
                        opt.active
                          ? "bg-[#EDF7F2] text-[#0F172A] border-[#CBEAD9]"
                          : "bg-white text-[#475569] border-[#E2E8F0] hover:bg-[#F8FAFC]"
                      }`}
                    >
                      <span
                        className={`w-4 h-4 rounded-full shrink-0 flex items-center justify-center border transition-colors ${
                          opt.active
                            ? "bg-[#0C6B41] border-[#0C6B41] text-white"
                            : "bg-white border-[#CBD5E1]"
                        }`}
                        aria-hidden="true"
                      >
                        {opt.active && <Check className="w-2.5 h-2.5 stroke-[3]" />}
                      </span>
                      <span>{opt.label}</span>
                    </button>
                  ))}
                </div>
              </div>
            )}
          </div>
          )}

          {!(formsLeftCollapsed && isFormsDesktop) && (
            <VerticalSplitHandle
              containerRef={formsSplitRef}
              locked={formsLayout.locked}
              onResizePct={setFormsLeftPct}
              minPct={18}
              maxPct={52}
            />
          )}

          {/* Right Live Paginated Print Preview */}
          <div className="flex-1 space-y-3 min-w-0 w-full">
            <div className="bg-white border border-[#E2E8F0] rounded-xl px-4 py-2.5 flex flex-wrap items-center justify-between gap-3">
              <div className="space-y-0.5 min-w-0">
                <div className="text-xs text-[#475569] tabular-nums">
                  <strong className="text-[#0F172A]">
                    {previewMode === "excel" ? "Excel native preview" : "Live preview"}
                  </strong>
                  <span className="mx-1.5 text-[#CBD5E1]" aria-hidden="true">·</span>
                  {pagesToExport.length} of {allPages.length} {allPages.length === 1 ? "page" : "pages"}
                  <span className="mx-1.5 text-[#CBD5E1]" aria-hidden="true">·</span>
                  {config.paperSize} {config.orientation}
                </div>
                <p className="text-[11px] text-[#64748B]">
                  {previewMode === "excel"
                    ? "Exact Microsoft Excel Print Areas, page breaks, fonts & margins"
                    : desktopApi?.isElectron && hasNativeExcel
                    ? "Fast HTML preview · Switch to Preview via Excel for exact Excel margins"
                    : "Built-in vector print preview"}
                  {lastPdfEngineUsed && (
                    <>
                      <span aria-hidden="true"> · </span>
                      <span>Last PDF: {lastPdfEngineUsed === "excel" ? "Microsoft Excel" : "Built-in"}</span>
                    </>
                  )}
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-2 text-xs shrink-0">
                <LayoutLockControls
                  locked={formsLayout.locked}
                  onToggleLock={toggleFormsLock}
                  onReset={resetFormsLayout}
                  leftPct={formsLayout.leftPct}
                  panelHeight={formsLayout.panelHeight}
                  leftCollapsed={formsLeftCollapsed}
                  onToggleLeftCollapsed={() => setFormsLeftCollapsed((v) => !v)}
                  collapseLabel="Forms panel"
                />
                {desktopApi?.isElectron &&
                  hasNativeExcel &&
                  typeof desktopApi.previewPdfNativeExcel === "function" && (
                    <div className="inline-flex items-center gap-0.5 p-0.5 bg-[#F1F5F9] rounded-lg">
                      <button
                        type="button"
                        onClick={() => setPreviewMode("html")}
                        title="Show instant built-in HTML page previews while adjusting fields and sheets."
                        className={`px-2.5 py-1 text-[11px] font-medium rounded-md whitespace-nowrap transition-colors ${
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
                        title="Render an exact PDF preview using Microsoft Excel in the background so you see true print margins, fonts, and page breaks."
                        className={`px-2.5 py-1 text-[11px] font-medium rounded-md whitespace-nowrap transition-colors disabled:opacity-45 ${
                          previewMode === "excel"
                            ? "bg-[#0C6B41] text-white shadow-sm"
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
                    title="Re-render the native Microsoft Excel PDF preview to reflect your latest field edits or sheet selection."
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-[#334155] bg-white border border-[#CBD5E1] rounded-lg hover:bg-[#F8FAFC] disabled:opacity-45 whitespace-nowrap"
                  >
                    <RefreshCw className={`w-3 h-3 ${isGeneratingNativePreview ? "animate-spin" : ""}`} aria-hidden="true" />
                    Refresh
                  </button>
                )}
                {previewMode === "html" && (
                  <div className="flex items-center gap-1">
                    <button
                      type="button"
                      onClick={() => setZoom((z) => Math.max(50, z - 25))}
                      disabled={zoom <= 50}
                      title="Zoom out the form preview by 25% to fit more of the page on screen."
                      aria-label="Zoom out"
                      className="p-1.5 text-[#475569] border border-[#E2E8F0] rounded-lg hover:bg-[#F8FAFC] disabled:opacity-40"
                    >
                      <ZoomOut className="w-3.5 h-3.5" />
                    </button>
                    <span className="w-11 text-center font-mono tabular-nums text-[#0F172A] text-[11px]">
                      {zoom}%
                    </span>
                    <button
                      type="button"
                      onClick={() => setZoom((z) => Math.min(125, z + 25))}
                      disabled={zoom >= 125}
                      title="Zoom in the form preview by 25% to check small text and borders closely."
                      aria-label="Zoom in"
                      className="p-1.5 text-[#475569] border border-[#E2E8F0] rounded-lg hover:bg-[#F8FAFC] disabled:opacity-40"
                    >
                      <ZoomIn className="w-3.5 h-3.5" />
                    </button>
                  </div>
                )}
              </div>
            </div>

            {sanityIssues.length > 0 && (
              <div className="bg-[#FFFBEB] border border-[#FDE68A] rounded-xl px-4 py-2.5 text-xs text-[#92400E] space-y-1">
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
              <div className="bg-white border border-[#E2E8F0] rounded-xl px-6 py-16 text-center">
                <FileText className="w-8 h-8 mx-auto text-[#94A3B8]" aria-hidden="true" />
                <p className="mt-3 text-sm font-medium text-[#0F172A]">
                  Select at least one Excel sheet to preview
                </p>
                <p className="mt-1 text-xs text-[#64748B]">
                  Use the Forms tab on the left to pick a preset or individual sheets.
                </p>
              </div>
            ) : previewMode === "excel" && nativePreviewUrl ? (
              <div className="space-y-2">
                {nativePreviewDirty && (
                  <div className="px-4 py-2 bg-[#FFFBEB] border border-[#FDE68A] rounded-xl flex items-center justify-between gap-2 text-xs text-[#92400E]">
                    <span>Forms or data changed since this Excel render.</span>
                    <button
                      type="button"
                      onClick={handleGenerateNativePreview}
                      disabled={isGeneratingNativePreview}
                      title="Re-run Microsoft Excel to update this preview with your latest edits or selected sheets."
                      className="px-2.5 py-1 text-[11px] font-medium bg-white border border-[#F59E0B] rounded-lg hover:bg-[#FEF3C7] whitespace-nowrap"
                    >
                      {isGeneratingNativePreview ? "Rendering..." : "Update preview"}
                    </button>
                  </div>
                )}
                <iframe
                  title="Microsoft Excel Native Print Preview"
                  src={nativePreviewUrl}
                  style={isFormsDesktop ? { height: `${formsLayout.panelHeight}px` } : undefined}
                  className="w-full h-[680px] bg-white border border-[#CBD5E1] rounded-xl"
                />
              </div>
            ) : (
              <div
                style={isFormsDesktop ? { maxHeight: `${formsLayout.panelHeight}px` } : undefined}
                className={`space-y-4 overflow-auto pr-1 pb-2 transition-opacity ${isPreviewUpdating ? "opacity-75" : ""}`}
              >
                {isPreviewUpdating && (
                  <div className="sticky top-0 z-10 flex items-center gap-2 px-3 py-1.5 bg-[#EFF7F3] border border-[#CBE7D8] rounded-lg text-[11px] font-medium text-[#0C6B41]">
                    <Loader2 className="w-3.5 h-3.5 animate-spin shrink-0" aria-hidden="true" />
                    <span>Updating form preview...</span>
                  </div>
                )}
                {deferredPages.map((page) => {
                  const inRange = allowedByRange.has(page.pageNumber);
                  const included = inRange && !excludedPageIds.has(page.id);
                  return (
                    <div
                      key={page.id}
                      className={`bg-white border rounded-xl overflow-hidden transition-opacity ${
                        included ? "border-[#CBD5E1]" : "border-[#E2E8F0] opacity-55"
                      }`}
                    >
                      <div className="px-4 py-2 bg-[#F8FAFC] border-b border-[#E2E8F0] flex flex-wrap items-center justify-between gap-2 text-xs">
                        <button
                          type="button"
                          disabled={!inRange}
                          onClick={() => togglePageInclude(page.id)}
                          aria-pressed={included}
                          title={
                            !inRange
                              ? "This page is outside your custom Page range filter."
                              : included
                              ? `Skip page ${page.pageNumber} (${page.sheetName}) from PDF export and printing.`
                              : `Include page ${page.pageNumber} (${page.sheetName}) in PDF export and printing.`
                          }
                          className="flex items-center gap-2 font-medium text-[#0F172A] disabled:cursor-not-allowed"
                        >
                          <span
                            className={`w-[18px] h-[18px] rounded-full shrink-0 flex items-center justify-center border transition-colors ${
                              included
                                ? "bg-[#0C6B41] border-[#0C6B41] text-white"
                                : "bg-white border-[#CBD5E1]"
                            }`}
                            aria-hidden="true"
                          >
                            {included && <Check className="w-3 h-3 stroke-[2.75]" />}
                          </span>
                          <span>
                            Page {page.pageNumber} · {page.sheetName}
                          </span>
                        </button>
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

                      <div className="p-3 sm:p-5 bg-[#E2E8F0]/55 overflow-x-auto">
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
        <BottomResizeHandle
          currentHeight={formsLayout.panelHeight}
          locked={formsLayout.locked}
          onResizeHeight={setFormsPanelHeight}
          minHeight={460}
          maxHeight={1400}
        />
        </>
      )}
    </div>
  );
};
