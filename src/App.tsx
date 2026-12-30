import { Suspense, lazy, useCallback, useEffect, useMemo, useRef, useState } from "react";
import {
  AlertCircle,
  ArrowRight,
  BookOpen,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FileText,
  HelpCircle,
  Layers,
  ListChecks,
  Menu,
  Monitor,
  PanelLeftClose,
  PanelLeftOpen,
  Printer,
  Scissors,
  Search,
  ShieldCheck,
  SlidersHorizontal,
  Sparkles,
  Undo2,
  Wand2,
  X,
} from "lucide-react";
import { DEFAULT_TEMPLATES } from "./data/templates";
import { APP_VERSION } from "./utils/appVersion";
import type {
  ActivityLogEntry,
  AiAuditResult,
  AiMiniToolsConfig,
  ApplicantRole,
  AppView,
  AutoLearnCandidate,
  BatchQueueItem,
  BrainAuditMemory,
  CustomSynonymEntry,
  WorkbookAuditResult,
  ExtractedFieldValue,
  ExtractionResult,
  JointAccountMode,
  LearnedRule,
  MasterRow,
  ParsedPdfDocument,
  ProgressState,
  RawTextLogEntry,
  SavedBoxLayoutProfile,
  SavedBoxLayoutRect,
  SheetTemplate,
  WorkbookProfile,
} from "./types";
import { appendActivity, loadActivityLog, saveActivityLog } from "./utils/activityLog";
import {
  loadPacketOverrides,
  savePacketOverrides,
  type AccountCategory,
  type AccountPacketType,
  type PacketOptionalFlags,
  type PacketOverridesByType,
} from "./utils/accountPacketRules";
import {
  dehydrateBatchItems,
  loadBatchItems,
  saveBatchItems,
} from "./utils/batchStorage";
import {
  applyBoxLayoutToExtraction,
  deleteBoxLayoutProfile,
  findMatchingBoxLayout,
  loadBoxLayoutProfiles,
  saveBoxLayoutProfiles,
  upsertBoxRectIntoProfile,
} from "./utils/boxLayoutProfiles";
import {
  buildExcelAwareTemplate,
  computeAutoSelectedFieldKeys,
  getActiveExcelMappedKeys,
} from "./utils/excelRequirementSync";
import { resolveAccountPacketSheets } from "./utils/accountPacketRules";
import {
  auditWorkbookFillWithMiniBrain,
  loadBrainMemory,
  recordBlockedMapping,
  removeBlockedMapping,
  saveBrainMemory,
} from "./utils/contextExpert";
import {
  enrichPreviewSuggestions,
  offlineAuditRecord,
  offlineSmartExtract,
  offlineSmartMapWorkbook,
  runValueContextRescue,
} from "./utils/offlineAi";
import {
  initSemanticBrain,
  loadAiMiniToolsConfig,
  loadCustomSynonyms,
  normalizeBasic,
  saveAiMiniToolsConfig,
  saveCustomSynonyms,
  upsertCustomSynonym,
} from "./utils/semanticBrain";
import {
  cleanAddressText,
  computeAverageConfidence,
  isPresentAddressLine1Label,
  isPresentAddressLine2Label,
  normalizeBankingFieldValue,
  splitAddressIntoTwoLines,
  splitBranchCodeAndName,
  validateExtractedFields,
} from "./utils/validation";
import { exportMasterWorkbook, importExistingMasterSheet } from "./utils/excelEngine";
import { detectBestTemplate, extractFieldsFromDocument } from "./utils/extractor";
import { getSuggestedPdfFilename } from "./utils/formPdfRenderer";
import { extractAllApplicantsFromDocument } from "./utils/jointExtractor";
import {
  discoverSynonymFromPdfValue,
  loadAutoLearnCandidates,
  loadLearnedRules,
  recordAutoLearnCorrection,
  saveAutoLearnCandidates,
  saveLearnedRules,
  upsertLearnedRule,
} from "./utils/learningEngine";
import { parseFlatPdf } from "./utils/pdfEngine";
import {
  analyzeExcelWorkbook,
  classifyFieldSection,
  CURRENT_WORKBOOK_ANALYZER_VERSION,
  reanalyzeWorkbookWithOptions,
} from "./utils/workbookAnalyzer";
import {
  clearAllSavedWorkspaceData,
  deleteWorkbookBuffer,
  loadActiveWorkbookId,
  loadWorkbookBuffer,
  loadWorkbookProfiles,
  saveActiveWorkbookId,
  saveWorkbookBuffer,
  saveWorkbookProfiles,
} from "./utils/workbookStorage";
import {
  detectPrimaryFormulaSourceRow,
  downloadExcelBuffer,
  fillWorkbookSurgically,
  getOutputWorkbookFileName,
  readMasterSheetCurrentValues,
  type ExcelDataCellSnapshot,
} from "./utils/workbookSurgicalFill";
import {
  exportPortableBackup,
  loadActiveTemplateId,
  loadAutoAppend,
  loadRawLogs,
  loadRows,
  loadTemplates,
  migrateTemplates,
  parseAndVerifyPortableBackup,
  saveActiveTemplateId,
  saveAutoAppend,
  saveRawLogs,
  saveRows,
  saveTemplates,
} from "./utils/storage";
import { CommandPalette, type CommandPaletteAction } from "./components/CommandPalette";
import { ExtractView } from "./components/ExtractView";
import { HoverTooltip } from "./components/HoverTooltip";
import { PWAInstallButton } from "./components/PWAInstallButton";
import { TaskProgressOverlay } from "./components/TaskProgressOverlay";

const BatchHistoryView = lazy(() =>
  import("./components/BatchHistoryView").then((m) => ({ default: m.BatchHistoryView }))
);
const WorkbookView = lazy(() =>
  import("./components/WorkbookView").then((m) => ({ default: m.WorkbookView }))
);
const FormsPdfView = lazy(() =>
  import("./components/FormsPdfView").then((m) => ({ default: m.FormsPdfView }))
);
const MasterSheetView = lazy(() =>
  import("./components/MasterSheetView").then((m) => ({ default: m.MasterSheetView }))
);
const FieldRulesView = lazy(() =>
  import("./components/FieldRulesView").then((m) => ({ default: m.FieldRulesView }))
);
const PortableWindowsView = lazy(() =>
  import("./components/PortableWindowsView").then((m) => ({ default: m.PortableWindowsView }))
);
const HelpManualView = lazy(() =>
  import("./components/HelpManualView").then((m) => ({ default: m.HelpManualView }))
);

type NavGroup = "Capture & Review" | "Excel & Print" | "Setup & Guide";

const NAV_GROUPS: NavGroup[] = ["Capture & Review", "Excel & Print", "Setup & Guide"];

const NAV_ITEMS: {
  id: AppView;
  label: string;
  group: NavGroup;
  icon: typeof FileText;
  tip: string;
}[] = [
  { id: "extract", label: "Extract PDF", group: "Capture & Review", icon: FileText, tip: "Upload customer PDFs, inspect extracted fields side-by-side, run AI Check, and fill your workbook" },
  { id: "batch", label: "Batch & Log", group: "Capture & Review", icon: ListChecks, tip: "Review queued multi-PDF batches, approve clean records, transfer in bulk, and inspect activity logs" },
  { id: "workbook", label: "Workbook (.xlsx)", group: "Excel & Print", icon: Layers, tip: "Upload and study your real Excel workbook, map/audit columns, fill data surgically, or clear workspace" },
  { id: "forms", label: "Forms PDF", group: "Excel & Print", icon: Printer, tip: "Select account packet form sheets, quick-edit records, preview forms, and export/print filled PDFs" },
  { id: "sheet", label: "Master Sheet", group: "Excel & Print", icon: FileSpreadsheet, tip: "View, search, sort, edit inline, import, or export your saved customer register rows" },
  { id: "rules", label: "Rules & Memory", group: "Setup & Guide", icon: SlidersHorizontal, tip: "Edit templates, field anchors, regex rules, learned PDF memory, and blocked column mappings" },
  { id: "portable", label: "Windows & Offline", group: "Setup & Guide", icon: Monitor, tip: "Check offline readiness, open portable data folder, and export/import verified .json backups" },
  { id: "help", label: "Help & Manual", group: "Setup & Guide", icon: BookOpen, tip: "Open the step-by-step User Manual, every-button guide, Mini Brain rules, shortcuts, and FAQ" },
];

const VIEW_TITLES: Record<AppView, string> = {
  extract: "Extract PDF",
  batch: "Batch Register & History",
  workbook: "Excel Workbook Automation",
  forms: "Export & Print Forms (PDF)",
  sheet: "Master Sheet",
  rules: "Rules & Memory",
  portable: "Windows & Offline",
  help: "User Manual & Help",
};

interface ElectronPortableStateApi {
  isElectron?: boolean;
  loadPortableState?: () => Promise<string | null>;
  savePortableState?: (jsonText: string) => Promise<{ saved: boolean; filePath?: string }>;
  saveBackup?: (payload: { fileName: string; jsonText: string }) => Promise<{ saved: boolean; filePath?: string }>;
}

function getPortableStateApi(): ElectronPortableStateApi | undefined {
  if (typeof window === "undefined") return undefined;
  return (window as unknown as { sheetBridgeDesktop?: ElectronPortableStateApi }).sheetBridgeDesktop;
}

export default function App() {
  const [view, setView] = useState<AppView>("extract");
  const [sidebarOpen, setSidebarOpen] = useState(false);
  const [sidebarCollapsed, setSidebarCollapsed] = useState<boolean>(() => {
    try {
      return localStorage.getItem("sheetbridge_sidebar_collapsed_v1") === "true";
    } catch {
      return false;
    }
  });
  const [paletteOpen, setPaletteOpen] = useState(false);

  const toggleSidebarCollapsed = useCallback(() => {
    setSidebarCollapsed((prev) => {
      const next = !prev;
      try {
        localStorage.setItem("sheetbridge_sidebar_collapsed_v1", String(next));
      } catch {
        // Ignore storage errors
      }
      return next;
    });
  }, []);

  const [templates, setTemplates] = useState<SheetTemplate[]>(() => loadTemplates());
  const [activeTemplateId, setActiveTemplateId] = useState<string>(() => {
    const initial = loadTemplates();
    const saved = loadActiveTemplateId(initial[0]?.id || DEFAULT_TEMPLATES[0].id);
    return initial.some((t) => t.id === saved) ? saved : initial[0]?.id || DEFAULT_TEMPLATES[0].id;
  });
  const [rows, setRows] = useState<MasterRow[]>(() => loadRows());
  const [rawLogs, setRawLogs] = useState<RawTextLogEntry[]>(() => loadRawLogs());
  const [learnedRules, setLearnedRules] = useState<LearnedRule[]>(() => loadLearnedRules());
  const [autoLearnCandidates, setAutoLearnCandidates] = useState<AutoLearnCandidate[]>(() =>
    loadAutoLearnCandidates()
  );
  const [customSynonyms, setCustomSynonyms] = useState<CustomSynonymEntry[]>(() =>
    loadCustomSynonyms()
  );
  const [aiConfig, setAiConfig] = useState<AiMiniToolsConfig>(() => loadAiMiniToolsConfig());
  const [lastLearnedUndo, setLastLearnedUndo] = useState<{
    previousCandidates: AutoLearnCandidate[];
    previousRules: LearnedRule[];
    previousSynonyms: CustomSynonymEntry[];
    previousTemplates: SheetTemplate[];
    description: string;
  } | null>(null);
  const [lastFieldUndo, setLastFieldUndo] = useState<{
    extraction: ExtractionResult;
    label: string;
  } | null>(null);
  const [autoDetectTemplate, setAutoDetectTemplate] = useState(true);
  const [autoAppendRows, setAutoAppendRows] = useState<boolean>(() => loadAutoAppend());
  const [autoSelectExcelOnly, setAutoSelectExcelOnly] = useState<boolean>(() => {
    try {
      const saved = localStorage.getItem("sheetbridge_auto_select_excel_only_v1");
      return saved === null ? true : saved === "true";
    } catch {
      return true;
    }
  });
  const [boxLayoutProfiles, setBoxLayoutProfiles] = useState<SavedBoxLayoutProfile[]>(() =>
    loadBoxLayoutProfiles()
  );
  const [packetOverrides, setPacketOverrides] = useState<PacketOverridesByType>(() =>
    loadPacketOverrides()
  );
  const [jointPacketMode, setJointPacketMode] = useState<JointAccountMode>("single");
  const [packetType, setPacketType] = useState<AccountPacketType>("asaan");
  const [accountCategory, setAccountCategory] = useState<AccountCategory>("auto");
  const [packetFlags, setPacketFlags] = useState<PacketOptionalFlags>({
    signDiffer: false,
    naSignDeclaration: false,
    providerIsBusiness: "auto",
  });

  const [currentPdf, setCurrentPdf] = useState<ParsedPdfDocument | null>(null);
  const [currentExtraction, setCurrentExtraction] = useState<ExtractionResult | null>(null);
  const [selectedFieldKeys, setSelectedFieldKeys] = useState<Set<string>>(new Set());
  const [lockedExcelCellRefs, setLockedExcelCellRefs] = useState<Set<string>>(new Set());
  const [excludedPdfCellRefs, setExcludedPdfCellRefs] = useState<Set<string>>(new Set());
  const [applicantRole, setApplicantRole] = useState<ApplicantRole>("Primary Applicant");
  const [currentBatchItemId, setCurrentBatchItemId] = useState<string | null>(null);
  const [batchItems, setBatchItems] = useState<BatchQueueItem[]>(() => loadBatchItems());
  const [focusRecordRequest, setFocusRecordRequest] = useState<{ id: string; nonce: number } | null>(
    null
  );
  const [activityLog, setActivityLog] = useState<ActivityLogEntry[]>(() => loadActivityLog());
  const [isTransferringBatch, setIsTransferringBatch] = useState(false);
  const [isProcessing, setIsProcessing] = useState(false);
  const [batchNotice, setBatchNotice] = useState<string | null>(null);
  const [lastError, setLastError] = useState<string | null>(null);

  // Offline multi-sheet Excel Workbook automation state
  const [workbookProfiles, setWorkbookProfiles] = useState<WorkbookProfile[]>(() =>
    loadWorkbookProfiles()
  );
  const [activeWorkbookId, setActiveWorkbookId] = useState<string | null>(() => {
    const list = loadWorkbookProfiles();
    const saved = loadActiveWorkbookId();
    if (saved && list.some((w) => w.id === saved)) return saved;
    return list[0]?.id || null;
  });
  const [isStudyingWorkbook, setIsStudyingWorkbook] = useState(false);
  const [isFillingWorkbook, setIsFillingWorkbook] = useState(false);
  const [workbookError, setWorkbookError] = useState<string | null>(null);
  const [workbookNotice, setWorkbookNotice] = useState<string | null>(null);

  // Offline Mini Brain state (100% bundled, zero internet)
  const [isAiReading, setIsAiReading] = useState(false);
  const [isAiAuditing, setIsAiAuditing] = useState(false);
  const [isAiMapping, setIsAiMapping] = useState(false);
  const [aiAuditResult, setAiAuditResult] = useState<AiAuditResult | null>(null);
  const [brainMemory, setBrainMemory] = useState<BrainAuditMemory>(() => loadBrainMemory());
  const [workbookAuditResult, setWorkbookAuditResult] = useState<WorkbookAuditResult | null>(null);
  const [excelCurrentValues, setExcelCurrentValues] = useState<Record<string, ExcelDataCellSnapshot>>({});
  const [excelOrderedFields, setExcelOrderedFields] = useState<ExcelDataCellSnapshot[]>([]);

  // Active task progress bar state
  const [taskProgress, setTaskProgress] = useState<ProgressState | null>(null);

  useEffect(() => {
    saveBrainMemory(brainMemory);
  }, [brainMemory]);

  useEffect(() => {
    initSemanticBrain().catch(() => {});
  }, []);

  // Debounce heavy localStorage JSON writes so typing/editing stays instantaneous, flushing on unload/hide
  const pendingSavesRef = useRef<Map<string, () => void>>(new Map());
  const saveTimersRef = useRef<Map<string, number>>(new Map());
  const mountedSavesRef = useRef<Set<string>>(new Set());

  const scheduleLocalSave = useCallback((key: string, fn: () => void, delayMs = 300) => {
    if (!mountedSavesRef.current.has(key)) {
      mountedSavesRef.current.add(key);
      return;
    }
    pendingSavesRef.current.set(key, fn);
    const existingTimer = saveTimersRef.current.get(key);
    if (existingTimer !== undefined) {
      window.clearTimeout(existingTimer);
    }
    const timer = window.setTimeout(() => {
      saveTimersRef.current.delete(key);
      const task = pendingSavesRef.current.get(key);
      if (task) {
        pendingSavesRef.current.delete(key);
        task();
      }
    }, delayMs);
    saveTimersRef.current.set(key, timer);
  }, []);

  useEffect(() => {
    const flushAllPendingSaves = () => {
      saveTimersRef.current.forEach((timerId) => window.clearTimeout(timerId));
      saveTimersRef.current.clear();
      if (pendingSavesRef.current.size === 0) return;
      const tasks = Array.from(pendingSavesRef.current.values());
      pendingSavesRef.current.clear();
      for (const task of tasks) {
        try {
          task();
        } catch {
          // Ignore storage quota / flush errors
        }
      }
    };
    const onVisibilityChange = () => {
      if (document.visibilityState === "hidden") flushAllPendingSaves();
    };
    window.addEventListener("beforeunload", flushAllPendingSaves);
    document.addEventListener("visibilitychange", onVisibilityChange);
    return () => {
      flushAllPendingSaves();
      window.removeEventListener("beforeunload", flushAllPendingSaves);
      document.removeEventListener("visibilitychange", onVisibilityChange);
    };
  }, []);

  useEffect(() => scheduleLocalSave("templates", () => saveTemplates(templates)), [templates, scheduleLocalSave]);
  useEffect(() => scheduleLocalSave("rows", () => saveRows(rows)), [rows, scheduleLocalSave]);
  useEffect(() => scheduleLocalSave("rawLogs", () => saveRawLogs(rawLogs)), [rawLogs, scheduleLocalSave]);
  useEffect(() => scheduleLocalSave("learnedRules", () => saveLearnedRules(learnedRules)), [learnedRules, scheduleLocalSave]);
  useEffect(() => scheduleLocalSave("autoLearnCandidates", () => saveAutoLearnCandidates(autoLearnCandidates)), [autoLearnCandidates, scheduleLocalSave]);
  useEffect(() => scheduleLocalSave("customSynonyms", () => saveCustomSynonyms(customSynonyms)), [customSynonyms, scheduleLocalSave]);
  useEffect(() => saveAiMiniToolsConfig(aiConfig), [aiConfig]);
  useEffect(() => saveActiveTemplateId(activeTemplateId), [activeTemplateId]);
  useEffect(() => saveAutoAppend(autoAppendRows), [autoAppendRows]);
  useEffect(() => {
    try {
      localStorage.setItem("sheetbridge_auto_select_excel_only_v1", String(autoSelectExcelOnly));
    } catch {
      // Ignore storage error
    }
  }, [autoSelectExcelOnly]);
  useEffect(() => scheduleLocalSave("boxLayoutProfiles", () => saveBoxLayoutProfiles(boxLayoutProfiles)), [boxLayoutProfiles, scheduleLocalSave]);
  useEffect(() => scheduleLocalSave("packetOverrides", () => savePacketOverrides(packetOverrides)), [packetOverrides, scheduleLocalSave]);
  useEffect(() => scheduleLocalSave("workbookProfiles", () => saveWorkbookProfiles(workbookProfiles)), [workbookProfiles, scheduleLocalSave]);
  useEffect(() => saveActiveWorkbookId(activeWorkbookId), [activeWorkbookId]);
  useEffect(() => scheduleLocalSave("batchItems", () => saveBatchItems(batchItems)), [batchItems, scheduleLocalSave]);
  useEffect(() => scheduleLocalSave("activityLog", () => saveActivityLog(activityLog)), [activityLog, scheduleLocalSave]);

  // Portable .exe folder hydration & auto-sync (keeps learning rules, templates, master profiles, and rows next to .exe)
  const portableHydratedRef = useRef(false);
  useEffect(() => {
    const api = getPortableStateApi();
    if (!api?.isElectron || typeof api.loadPortableState !== "function") {
      portableHydratedRef.current = true;
      return;
    }
    api
      .loadPortableState()
      .then((raw) => {
        if (!raw) return;
        const data = JSON.parse(raw);
        if (Array.isArray(data.templates) && data.templates.length > 0) {
          setTemplates(migrateTemplates(data.templates));
        }
        if (Array.isArray(data.rows)) setRows(data.rows);
        if (Array.isArray(data.rawLogs)) setRawLogs(data.rawLogs);
        if (Array.isArray(data.learnedRules)) setLearnedRules(data.learnedRules);
        if (Array.isArray(data.autoLearnCandidates)) setAutoLearnCandidates(data.autoLearnCandidates);
        if (Array.isArray(data.customSynonyms)) setCustomSynonyms(data.customSynonyms);
        if (data.aiConfig && typeof data.aiConfig === "object") setAiConfig(data.aiConfig);
        if (typeof data.activeTemplateId === "string" && data.activeTemplateId) {
          setActiveTemplateId(data.activeTemplateId);
        }
        if (typeof data.autoAppendRows === "boolean") setAutoAppendRows(data.autoAppendRows);
        if (typeof data.autoSelectExcelOnly === "boolean") setAutoSelectExcelOnly(data.autoSelectExcelOnly);
        if (Array.isArray(data.boxLayoutProfiles)) setBoxLayoutProfiles(data.boxLayoutProfiles);
        if (data.packetOverrides && typeof data.packetOverrides === "object") {
          setPacketOverrides(data.packetOverrides);
        }
        if (Array.isArray(data.workbookProfiles)) setWorkbookProfiles(data.workbookProfiles);
        if (typeof data.activeWorkbookId === "string" || data.activeWorkbookId === null) {
          setActiveWorkbookId(data.activeWorkbookId);
        }
        if (Array.isArray(data.batchItems)) setBatchItems(data.batchItems);
        if (Array.isArray(data.activityLog)) setActivityLog(data.activityLog);
      })
      .catch(() => {})
      .finally(() => {
        portableHydratedRef.current = true;
      });
  }, []);

  useEffect(() => {
    if (!portableHydratedRef.current) return;
    const api = getPortableStateApi();
    if (!api?.isElectron || typeof api.savePortableState !== "function") return;
    const timer = window.setTimeout(() => {
      try {
        const snapshot = JSON.stringify({
          savedAt: new Date().toISOString(),
          templates,
          rows,
          rawLogs,
          learnedRules,
          autoLearnCandidates,
          customSynonyms,
          aiConfig,
          activeTemplateId,
          autoAppendRows,
          autoSelectExcelOnly,
          boxLayoutProfiles,
          packetOverrides,
          workbookProfiles,
          activeWorkbookId,
          batchItems: dehydrateBatchItems(batchItems),
          activityLog,
        });
        api.savePortableState?.(snapshot).catch(() => {});
      } catch {
        // Ignore serialization edge cases
      }
    }, 350);
    return () => window.clearTimeout(timer);
  }, [
    templates,
    rows,
    rawLogs,
    learnedRules,
    autoLearnCandidates,
    customSynonyms,
    aiConfig,
    activeTemplateId,
    autoAppendRows,
    autoSelectExcelOnly,
    boxLayoutProfiles,
    packetOverrides,
    workbookProfiles,
    activeWorkbookId,
    batchItems,
    activityLog,
  ]);

  const currentBatchItem = useMemo(
    () => batchItems.find((b) => b.id === currentBatchItemId) || null,
    [batchItems, currentBatchItemId]
  );

  const isCurrentApproved = Boolean(
    currentBatchItem &&
      (currentBatchItem.status === "approved" || currentBatchItem.status === "transferred")
  );

  const activeWorkbook = useMemo(
    () => workbookProfiles.find((w) => w.id === activeWorkbookId) || workbookProfiles[0] || null,
    [workbookProfiles, activeWorkbookId]
  );

  const activeTemplate = useMemo(
    () => templates.find((t) => t.id === activeTemplateId) || templates[0] || DEFAULT_TEMPLATES[0],
    [templates, activeTemplateId]
  );

  const excelSync = useMemo(
    () => buildExcelAwareTemplate(activeTemplate, activeWorkbook, customSynonyms),
    [activeTemplate, activeWorkbook, customSynonyms]
  );

  const effectiveTemplate = excelSync.effectiveTemplate;
  const effectiveWorkbook = excelSync.syncedWorkbook || activeWorkbook;
  const excelSyncedColCount = excelSync.dynamicFieldCount;

  const activePacketFormSheetNames = useMemo<Set<string> | null>(() => {
    if (!effectiveWorkbook) return null;
    const resolved = resolveAccountPacketSheets(
      effectiveWorkbook.sheets,
      effectiveWorkbook.masterSheetName,
      {
        packetType,
        category: accountCategory,
        flags: packetFlags,
        primaryValues: currentExtraction?.rowValues,
        customOverride: packetOverrides[packetType],
      }
    );
    return resolved.allSelectedSheets.size > 0 ? resolved.allSelectedSheets : null;
  }, [
    effectiveWorkbook,
    packetType,
    accountCategory,
    packetFlags,
    packetOverrides,
    currentExtraction?.rowValues,
  ]);

  const activePacketSheetSig = useMemo(
    () => (activePacketFormSheetNames ? Array.from(activePacketFormSheetNames).sort().join("|") : ""),
    [activePacketFormSheetNames]
  );

  const activeExcelMappedKeys = useMemo(
    () => getActiveExcelMappedKeys(effectiveWorkbook, activePacketFormSheetNames),
    [effectiveWorkbook, activePacketSheetSig]
  );

  const initialAutoSelectSnapKeyRef = useRef<string>("");

  // Load ordered Excel Data Sheet labels + existing cell values for side-by-side comparison
  useEffect(() => {
    let alive = true;
    if (!effectiveWorkbook?.id) {
      setExcelCurrentValues({});
      setExcelOrderedFields([]);
      initialAutoSelectSnapKeyRef.current = "";
      return;
    }
    loadWorkbookBuffer(effectiveWorkbook.id)
      .then(async (buf) => {
        if (!alive || !buf) return;
        const snap = await readMasterSheetCurrentValues(buf, effectiveWorkbook);
        if (!alive) return;
        setExcelCurrentValues(snap.byKey);
        setExcelOrderedFields(snap.ordered);
        const snapKey = `${effectiveWorkbook.id}:${currentPdf?.fileName || ""}:${packetType}`;
        if (
          currentExtraction &&
          snap.ordered.length > 0 &&
          initialAutoSelectSnapKeyRef.current !== snapKey
        ) {
          initialAutoSelectSnapKeyRef.current = snapKey;
          setSelectedFieldKeys(
            computeAutoSelectedFieldKeys(
              currentExtraction.fields,
              effectiveWorkbook,
              autoSelectExcelOnly,
              activePacketFormSheetNames,
              packetType,
              snap.ordered
            )
          );
        }
      })
      .catch(() => {
        if (alive) {
          setExcelCurrentValues({});
          setExcelOrderedFields([]);
        }
      });
    return () => {
      alive = false;
    };
  }, [
    effectiveWorkbook?.id,
    effectiveWorkbook?.lastUpdatedAt,
    effectiveWorkbook?.masterSheetName,
    excelSyncedColCount,
  ]);

  // Silent upgrade for previously saved WorkbookProfiles analyzed with older mapping/spacer logic
  const workbookUpgradeSig = useMemo(
    () => workbookProfiles.map((p) => `${p.id}:${p.analyzerVersion ?? 0}`).join("|"),
    [workbookProfiles]
  );
  const upgradingWbIdsRef = useRef<Set<string>>(new Set());
  useEffect(() => {
    const outdated = workbookProfiles.filter(
      (p) => (p.analyzerVersion ?? 0) < CURRENT_WORKBOOK_ANALYZER_VERSION && !upgradingWbIdsRef.current.has(p.id)
    );
    if (outdated.length === 0) return;
    let alive = true;
    for (const prof of outdated) {
      upgradingWbIdsRef.current.add(prof.id);
      loadWorkbookBuffer(prof.id)
        .then(async (buf) => {
          if (!alive || !buf) {
            upgradingWbIdsRef.current.delete(prof.id);
            return;
          }
          const refreshed = await reanalyzeWorkbookWithOptions(
            prof,
            buf,
            activeTemplate,
            prof.masterSheetName || undefined,
            undefined,
            customSynonyms
          );
          upgradingWbIdsRef.current.delete(prof.id);
          if (!alive) return;
          const preserved = { ...refreshed, lastUpdatedAt: prof.lastUpdatedAt };
          setWorkbookProfiles((prev) =>
            prev.map((item) => (item.id === prof.id ? preserved : item))
          );
          if (currentPdf && (effectiveWorkbook?.id === prof.id || !effectiveWorkbook)) {
            const synced = buildExcelAwareTemplate(activeTemplate, preserved, customSynonyms).effectiveTemplate;
            const nextExt = extractFieldsFromDocument(currentPdf, synced, learnedRules, customSynonyms, aiConfig);
            setCurrentExtraction(nextExt);
            setSelectedFieldKeys(
              computeAutoSelectedFieldKeys(
                nextExt.fields,
                preserved,
                autoSelectExcelOnly,
                activePacketFormSheetNames,
                packetType,
                excelOrderedFields
              )
            );
          }
        })
        .catch(() => {
          upgradingWbIdsRef.current.delete(prof.id);
        });
    }
    return () => {
      alive = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [workbookUpgradeSig]);

  // Automatically re-compute selected fields when Account Type, Form Overrides, Workbook ID, or Auto-select mode changes.
  // Deliberately exclude effectiveWorkbook?.lastUpdatedAt so clicking Fill Sheet never overwrites the operator's unchecked boxes.
  useEffect(() => {
    if (!currentExtraction) return;
    setSelectedFieldKeys(
      computeAutoSelectedFieldKeys(
        currentExtraction.fields,
        effectiveWorkbook,
        autoSelectExcelOnly,
        activePacketFormSheetNames,
        packetType,
        excelOrderedFields
      )
    );
    // Intentionally exclude currentExtraction edits so user's manual checkbox ticks on the current PDF stay intact during typing
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [autoSelectExcelOnly, effectiveWorkbook?.id, activePacketSheetSig, packetType]);

  const activeTemplateRows = useMemo(
    () => rows.filter((r) => r.templateId === activeTemplate.id),
    [rows, activeTemplate.id]
  );

  const activeLearnedCount = useMemo(
    () => learnedRules.filter((r) => r.templateId === activeTemplate.id).length,
    [learnedRules, activeTemplate.id]
  );

  const handleSelectTemplate = useCallback(
    (nextId: string) => {
      setActiveTemplateId(nextId);
      setAiAuditResult(null);
      const nextTpl = templates.find((t) => t.id === nextId);
      if (currentPdf && nextTpl) {
        const syncedNext = buildExcelAwareTemplate(
          nextTpl,
          activeWorkbook,
          customSynonyms
        ).effectiveTemplate;
        const nextExt = extractFieldsFromDocument(
          currentPdf,
          syncedNext,
          learnedRules,
          customSynonyms,
          aiConfig
        );
        setCurrentExtraction(nextExt);
        setSelectedFieldKeys(
          computeAutoSelectedFieldKeys(
            nextExt.fields,
            effectiveWorkbook,
            autoSelectExcelOnly,
            activePacketFormSheetNames,
            packetType,
            excelOrderedFields
          )
        );
      }
    },
    [templates, currentPdf, learnedRules, activeWorkbook, effectiveWorkbook, autoSelectExcelOnly, activePacketFormSheetNames, packetType, excelOrderedFields, customSynonyms, aiConfig]
  );

  const processPdfFiles = useCallback(
    async (fileList: FileList | File[]) => {
      const files = Array.from(fileList).filter(
        (f) => f.type === "application/pdf" || f.name.toLowerCase().endsWith(".pdf")
      );
      if (files.length === 0) {
        setLastError("Please select one or more .pdf files.");
        return;
      }

      setIsProcessing(true);
      setLastError(null);
      setBatchNotice(null);
      setTaskProgress({
        active: true,
        label: files.length === 1 ? "Extracting PDF form" : `Processing ${files.length} PDF forms`,
        detail: files[0].name,
        percent: 2,
        current: 1,
        total: files.length,
      });

      const newRows: MasterRow[] = [];
      const newLogs: RawTextLogEntry[] = [];
      let lastDoc: ParsedPdfDocument | null = null;
      let lastResult: ExtractionResult | null = null;
      let lastTplId = activeTemplateId;

      const newBatchEntries: BatchQueueItem[] = [];
      try {
        for (let fileIdx = 0; fileIdx < files.length; fileIdx++) {
          const file = files[fileIdx];
          const parsed = await parseFlatPdf(file, (p) => {
            const overall = Math.round(((fileIdx + p.percent / 100) / files.length) * 96);
            setTaskProgress({
              active: true,
              label:
                files.length === 1
                  ? "Extracting PDF form"
                  : `Processing PDF ${fileIdx + 1} of ${files.length}`,
              detail: p.detail,
              percent: Math.max(2, Math.min(96, overall)),
              current: fileIdx + 1,
              total: files.length,
            });
          });
          setTaskProgress({
            active: true,
            label:
              files.length === 1
                ? "Extracting PDF form"
                : `Processing PDF ${fileIdx + 1} of ${files.length}`,
            detail: `Validating extracted fields for ${parsed.fileName}...`,
            percent: Math.round(((fileIdx + 0.98) / files.length) * 96),
            current: fileIdx + 1,
            total: files.length,
          });
          const baseMatchedTpl = autoDetectTemplate
            ? detectBestTemplate(parsed, templates, activeTemplateId)
            : activeTemplate;
          const matchedTpl = buildExcelAwareTemplate(
            baseMatchedTpl,
            effectiveWorkbook,
            customSynonyms
          ).effectiveTemplate;

          const detectedHolders = extractAllApplicantsFromDocument(
            parsed,
            matchedTpl,
            learnedRules,
            applicantRole,
            customSynonyms,
            aiConfig
          );
          const isMultiHolder = detectedHolders.length > 1;

          const hasReadableContent =
            parsed.hasTextLayer || (Boolean(parsed.ocrUsed) && parsed.lines.length > 0);

          const matchingBoxProfile = findMatchingBoxLayout(parsed, boxLayoutProfiles);
          let boxAppliedCount = 0;

          for (const holder of detectedHolders) {
            let result = holder.extraction;
            if (matchingBoxProfile) {
              const applied = applyBoxLayoutToExtraction(parsed, result, matchingBoxProfile);
              result = applied.extraction;
              holder.extraction = result;
              boxAppliedCount += applied.filledCount;
            }
            const issues = validateExtractedFields(result.fields, matchedTpl, hasReadableContent);
            const errorCount = issues.filter((i) => i.severity === "error").length;
            const warningCount = issues.filter((i) => i.severity === "warning").length;
            const avgConfidence = computeAverageConfidence(result.fields);
            const filledCount = result.fields.filter((f) => f.value.trim() !== "").length;

            const displayFileName = isMultiHolder
              ? `${parsed.fileName} (${holder.role})`
              : parsed.fileName;

            const batchItem: BatchQueueItem = {
              id: `bqi-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
              fileName: displayFileName,
              templateId: matchedTpl.id,
              templateName: matchedTpl.name,
              applicantRole: holder.role,
              pageCount: holder.pageNumbers.length || parsed.pageCount,
              hasTextLayer: parsed.hasTextLayer,
              ocrUsed: parsed.ocrUsed,
              ocrConfidence: parsed.ocrConfidence,
              filledCount,
              totalFields: result.fields.length,
              avgConfidence,
              errorCount,
              warningCount,
              status: hasReadableContent ? "pending" : "needs-ocr",
              addedAt: new Date().toISOString(),
              extractedValues: { ...result.rowValues },
              incomeStatus: holder.incomeStatus,
              accountTitle: holder.accountTitle,
              customerName: holder.customerName,
              pdfDoc: parsed,
              extraction: result,
            };
            newBatchEntries.push(batchItem);

            if (autoAppendRows && hasReadableContent) {
              newRows.push({
                id: `row-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
                templateId: matchedTpl.id,
                sourceFile: displayFileName,
                addedAt: new Date().toISOString(),
                pageCount: holder.pageNumbers.length || parsed.pageCount,
                applicantRole: holder.role,
                values: { ...result.rowValues },
              });
            }
          }

          if (matchingBoxProfile && boxAppliedCount > 0) {
            setBoxLayoutProfiles((prev) =>
              prev.map((p) =>
                p.id === matchingBoxProfile.id ? { ...p, useCount: p.useCount + 1 } : p
              )
            );
          }

          lastDoc = parsed;
          lastResult = detectedHolders[0].extraction;
          lastTplId = matchedTpl.id;

          newLogs.push({
            id: `log-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
            sourceFile: parsed.fileName,
            templateName: isMultiHolder
              ? `${matchedTpl.name} (${detectedHolders.length} applicants)`
              : matchedTpl.name,
            pageCount: parsed.pageCount,
            extractedAt: parsed.extractedAt,
            textPreview: parsed.fullText.slice(0, 2000),
            charCount: parsed.fullText.length,
          });
        }

        if (newBatchEntries.length > 0) {
          setBatchItems((prev) => [...newBatchEntries, ...prev]);
          const focusEntry = newBatchEntries[0];
          setCurrentBatchItemId(focusEntry.id);
          setActivityLog((prev) =>
            appendActivity(
              prev,
              "pdf-imported",
              newBatchEntries.length === 1
                ? `Imported "${focusEntry.fileName}" (${focusEntry.filledCount}/${focusEntry.totalFields} fields, ${focusEntry.avgConfidence}% avg confidence)`
                : files.length === 1
                  ? `Detected ${newBatchEntries.length} applicants in joint PDF "${files[0].name}"`
                  : `Imported batch of ${files.length} PDFs (${newBatchEntries.length} applicant records)`,
              focusEntry.fileName
            )
          );
        }

        if (lastDoc && lastResult) {
          setCurrentPdf(lastDoc);
          setCurrentExtraction(lastResult);
          const autoAudit = offlineAuditRecord(effectiveTemplate.name, lastResult.rowValues, {
            packetType,
            memory: brainMemory,
          });
          setAiAuditResult(
            autoAudit.findings.some((f) => f.severity === "error" || f.severity === "warning")
              ? autoAudit
              : null
          );
          setSelectedFieldKeys(
            computeAutoSelectedFieldKeys(
              lastResult.fields,
              effectiveWorkbook,
              autoSelectExcelOnly,
              activePacketFormSheetNames,
              packetType,
              excelOrderedFields
            )
          );
          setExcludedPdfCellRefs(new Set());
          setActiveTemplateId(lastTplId);
        }

        if (newLogs.length > 0) {
          setRawLogs((prev) => [...newLogs, ...prev]);
        }

        if (newRows.length > 0) {
          setRows((prev) => [...prev, ...newRows]);
          setBatchNotice(
            newRows.length === 1
              ? `Extracted ${newRows[0].sourceFile} and added 1 row.`
              : files.length === 1
                ? `Detected ${newRows.length} applicants in joint PDF — added ${newRows.length} separate rows.`
                : `Processed ${files.length} PDF files (${newRows.length} applicant rows added).`
          );
        } else if (newBatchEntries.length > 1) {
          setBatchNotice(
            files.length === 1
              ? `Detected ${newBatchEntries.length} applicants in joint PDF — queued separately for review.`
              : `Added ${newBatchEntries.length} applicant records to the Batch Register for review & approval.`
          );
        }
      } catch (err) {
        setLastError(
          err instanceof Error
            ? `Failed to read PDF: ${err.message}`
            : "Failed to parse the selected PDF file."
        );
      } finally {
        setTaskProgress({
          active: true,
          label: "Complete",
          detail: "Finished extracting PDF",
          percent: 100,
        });
        window.setTimeout(() => setTaskProgress(null), 160);
        setIsProcessing(false);
      }
    },
    [
      templates,
      activeTemplate,
      activeTemplateId,
      autoDetectTemplate,
      autoAppendRows,
      autoSelectExcelOnly,
      boxLayoutProfiles,
      learnedRules,
      applicantRole,
      effectiveWorkbook,
      customSynonyms,
      aiConfig,
    ]
  );

  const promoteAnchorIntoTemplate = useCallback(
    (templateId: string, fieldKey: string, anchor: string) => {
      const clean = anchor.replace(/\s+/g, " ").trim();
      if (!clean || clean.length < 2) return;
      setTemplates((prev) =>
        prev.map((tpl) => {
          if (tpl.id !== templateId) return tpl;
          return {
            ...tpl,
            fields: tpl.fields.map((f) => {
              if (f.key !== fieldKey) return f;
              if (f.anchors.some((a) => a.toLowerCase() === clean.toLowerCase())) return f;
              return { ...f, anchors: [...f.anchors, clean] };
            }),
          };
        })
      );
    },
    []
  );

  const syncActiveBatchItem = useCallback(
    (nextExtraction: ExtractionResult) => {
      if (!currentBatchItemId || !currentPdf) return;
      const hasReadable =
        currentPdf.hasTextLayer || (Boolean(currentPdf.ocrUsed) && currentPdf.lines.length > 0);
      const issues = validateExtractedFields(
        nextExtraction.fields,
        effectiveTemplate,
        hasReadable
      );
      const filledCount = nextExtraction.fields.filter((f) => f.value.trim() !== "").length;
      const avgConfidence = computeAverageConfidence(nextExtraction.fields);
      const errorCount = issues.filter((i) => i.severity === "error").length;
      const warningCount = issues.filter((i) => i.severity === "warning").length;

      setBatchItems((prev) =>
        prev.map((item) =>
          item.id === currentBatchItemId
            ? {
                ...item,
                filledCount,
                avgConfidence,
                errorCount,
                warningCount,
                extractedValues: { ...nextExtraction.rowValues },
                extraction: nextExtraction,
              }
            : item
        )
      );
    },
    [currentBatchItemId, currentPdf, effectiveTemplate]
  );

  const handleUpdateFieldValue = (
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
  ) => {
    if (!currentExtraction) return;
    const prevFieldVal = currentExtraction.rowValues[fieldKey] ?? "";
    if (prevFieldVal !== value) {
      const prevLabel =
        currentExtraction.fields.find((f) => f.key === fieldKey)?.label || fieldKey;
      setLastFieldUndo({ extraction: currentExtraction, label: prevLabel });
    }
    const nextRowValues = { ...currentExtraction.rowValues, [fieldKey]: value };
    const nextFields = currentExtraction.fields.map((f) =>
      f.key === fieldKey
        ? {
            ...f,
            value,
            source: value.trim() ? ("manual" as const) : ("missing" as const),
            aiReason: value.trim()
              ? meta?.sourceLabel
                ? `Picked from PDF "${meta.sourceLabel}"`
                : "Manually verified"
              : f.aiReason,
            aiSuggestion: undefined,
            sourceLabel: meta?.sourceLabel ?? f.sourceLabel,
            section: meta?.section ?? f.section,
            occurrence: meta?.occurrence ?? f.occurrence,
            page: meta?.page ?? f.page,
            normX: meta?.normX ?? f.normX,
            normY: meta?.normY ?? f.normY,
            normW: meta?.normW ?? f.normW,
            normH: meta?.normH ?? f.normH,
            matchedLine: meta?.matchedLine ?? f.matchedLine,
          }
        : f
    );
    const nextExtraction: ExtractionResult = {
      ...currentExtraction,
      rowValues: nextRowValues,
      fields: nextFields,
    };
    setCurrentExtraction(nextExtraction);
    syncActiveBatchItem(nextExtraction);

    const targetField = currentExtraction.fields.find((f) => f.key === fieldKey);
    const targetLabel = targetField?.label || fieldKey;

    if (aiConfig.autoLearnSingleEdit && meta?.sourceLabel) {
      const undoSnap = {
        previousCandidates: autoLearnCandidates,
        previousRules: learnedRules,
        previousSynonyms: customSynonyms,
        previousTemplates: templates,
        description: `Removed "${meta.sourceLabel}" → "${targetLabel}"`,
      };
      const autoRes = recordAutoLearnCorrection(
        autoLearnCandidates,
        learnedRules,
        {
          templateId: activeTemplate.id,
          fieldKey,
          fieldLabel: targetLabel,
          sourceLabel: meta.sourceLabel,
          section: meta.section,
          occurrence: meta.occurrence,
          page: meta.page,
          normX: meta.normX,
          normY: meta.normY,
          value,
        },
        true
      );
      setAutoLearnCandidates(autoRes.candidates);
      if (autoRes.promoted && autoRes.cleanAnchor) {
        setLearnedRules(autoRes.rules);
        promoteAnchorIntoTemplate(activeTemplate.id, fieldKey, autoRes.cleanAnchor);
        setCustomSynonyms((prev) =>
          upsertCustomSynonym(prev, {
            phrase: autoRes.cleanAnchor!,
            targetKey: fieldKey,
            targetLabel,
            origin: "single-edit",
          }).list
        );
        setLastLearnedUndo(undoSnap);
        setActivityLog((prev) =>
          appendActivity(
            prev,
            "rule-learned",
            `Learned "${autoRes.cleanAnchor}" → "${targetLabel}" from single edit`,
            activeTemplate.name
          )
        );
        setBatchNotice(
          `Learned "${autoRes.cleanAnchor}" → "${targetLabel}" automatically from your edit.`
        );
      }
    } else if (
      aiConfig.autoLearnSingleEdit &&
      !meta?.sourceLabel &&
      value.trim().length >= 3 &&
      currentPdf
    ) {
      // Reverse value discovery: user typed a value directly -> check if it sits beside a PDF label
      const discovered = discoverSynonymFromPdfValue(value, currentPdf.pairs, currentPdf.lines);
      if (
        discovered &&
        discovered.sourceLabel &&
        normalizeBasic(discovered.sourceLabel) !== normalizeBasic(targetLabel) &&
        normalizeBasic(discovered.sourceLabel) !== normalizeBasic(fieldKey)
      ) {
        const undoSnap = {
          previousCandidates: autoLearnCandidates,
          previousRules: learnedRules,
          previousSynonyms: customSynonyms,
          previousTemplates: templates,
          description: `Removed reverse match "${discovered.sourceLabel}" → "${targetLabel}"`,
        };
        const autoRes = recordAutoLearnCorrection(
          autoLearnCandidates,
          learnedRules,
          {
            templateId: activeTemplate.id,
            fieldKey,
            fieldLabel: targetLabel,
            sourceLabel: discovered.sourceLabel,
            section: discovered.section,
            occurrence: discovered.occurrence,
            page: discovered.page,
            normX: discovered.normX,
            normY: discovered.normY,
            value,
          },
          true
        );
        setAutoLearnCandidates(autoRes.candidates);
        if (autoRes.promoted && autoRes.cleanAnchor) {
          setLearnedRules(autoRes.rules);
          promoteAnchorIntoTemplate(activeTemplate.id, fieldKey, autoRes.cleanAnchor);
          setCustomSynonyms((prev) =>
            upsertCustomSynonym(prev, {
              phrase: autoRes.cleanAnchor!,
              targetKey: fieldKey,
              targetLabel,
              origin: "reverse-value",
            }).list
          );
          setLastLearnedUndo(undoSnap);
          setActivityLog((prev) =>
            appendActivity(
              prev,
              "rule-learned",
              `Smart learned "${autoRes.cleanAnchor}" → "${targetLabel}" via value match`,
              activeTemplate.name
            )
          );
          setBatchNotice(
            `Smart learn: matched "${value.trim()}" with PDF label "${autoRes.cleanAnchor}" → "${targetLabel}".`
          );
        }
      }
    }
  };

  const handleTeachField = (field: ExtractedFieldValue) => {
    if (!field.sourceLabel && typeof field.normY !== "number") return;
    setLearnedRules((prev) =>
      upsertLearnedRule(prev, {
        templateId: activeTemplate.id,
        fieldKey: field.key,
        fieldLabel: field.label,
        sourceLabel: field.sourceLabel || "",
        section: field.section || "",
        occurrence: field.occurrence,
        page: field.page,
        normX: field.normX,
        normY: field.normY,
        sampleValue: field.value,
      })
    );
    if (field.sourceLabel) {
      promoteAnchorIntoTemplate(activeTemplate.id, field.key, field.sourceLabel);
    }
    setActivityLog((prev) =>
      appendActivity(
        prev,
        "rule-learned",
        `Taught "${field.label}" from "${field.sourceLabel || "saved position"}"`,
        activeTemplate.name
      )
    );
    setBatchNotice(
      `Remembered mapping: "${field.label}" will read from "${field.sourceLabel || "saved position"}" on future PDFs.`
    );
  };

  const handleTeachExcelRowMapping = (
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
    const cleanLabel = (sourceLabel || "").trim();
    const cleanVal = (value || "").trim();
    const tplField = effectiveTemplate.fields.find((f) => f.key === fieldKey);
    const targetLabel = tplField?.label || fieldKey.replace(/_/g, " ");

    handleUpdateFieldValue(fieldKey, cleanVal, {
      sourceLabel: cleanLabel,
      section: meta?.section,
      occurrence: meta?.occurrence,
      page: meta?.page,
      normX: meta?.normX,
      normY: meta?.normY,
      normW: meta?.normW,
      normH: meta?.normH,
      matchedLine: cleanLabel ? `${cleanLabel}: ${cleanVal}` : cleanVal,
    });

    setSelectedFieldKeys((prev) => new Set([...prev, fieldKey]));

    if (cleanLabel) {
      setLearnedRules((prev) =>
        upsertLearnedRule(prev, {
          templateId: activeTemplate.id,
          fieldKey,
          fieldLabel: targetLabel,
          sourceLabel: cleanLabel,
          section: meta?.section || "",
          occurrence: meta?.occurrence,
          page: meta?.page,
          normX: meta?.normX,
          normY: meta?.normY,
          sampleValue: cleanVal,
        })
      );
      promoteAnchorIntoTemplate(activeTemplate.id, fieldKey, cleanLabel);
      setCustomSynonyms((prev) =>
        upsertCustomSynonym(prev, {
          phrase: cleanLabel,
          targetKey: fieldKey,
          targetLabel,
          origin: "manual",
        }).list
      );
    }

    setActivityLog((prev) =>
      appendActivity(
        prev,
        "rule-learned",
        `Taught "${cleanLabel || "custom value"}" → "${targetLabel}"`,
        activeTemplate.name
      )
    );
    setBatchNotice(
      `Saved & mapped "${cleanLabel || "value"}" to "${targetLabel}" (${cleanVal || "blank"}).`
    );
  };

  // --- 100% Offline Embedded AI Mini Tools (zero internet, zero cloud calls) ---
  const handleAiReadForm = () => {
    if (!currentPdf || !currentExtraction) return;
    setIsAiReading(true);
    setLastError(null);
    setBatchNotice(null);
    try {
      const result = offlineSmartExtract(
        currentPdf,
        effectiveTemplate,
        currentExtraction.fields,
        learnedRules,
        customSynonyms,
        aiConfig
      );
      const aiByKey = new Map(
        result.fields
          .filter((item) => item && typeof item.key === "string" && item.value?.trim())
          .map((item) => [item.key, item])
      );

      let updatedCount = 0;
      const nextRowValues = { ...currentExtraction.rowValues };
      const preEnrichedFields = currentExtraction.fields.map((field) => {
        const hit = aiByKey.get(field.key);
        if (!hit) return field;
        const val = hit.value.trim();
        if (!val) return field;
        if ((field.source === "manual" || field.source === "learned") && field.value.trim()) {
          return field;
        }
        updatedCount += 1;
        nextRowValues[field.key] = val;
        return {
          ...field,
          value: val,
          source: "mini-ai" as const,
          confidence: Math.round(Math.max(1, Math.min(100, hit.confidence || 85))),
          page: hit.page ?? field.page,
          normX: hit.normX ?? field.normX,
          normY: hit.normY ?? field.normY,
          normW: hit.normW ?? field.normW,
          normH: hit.normH ?? field.normH,
          sourceLabel: hit.sourceLabel ?? field.sourceLabel,
          aiReason: hit.aiReason ?? field.aiReason,
          aiSuggestion: undefined,
        };
      });

      const enrichedFields = enrichPreviewSuggestions(
        currentPdf,
        preEnrichedFields,
        effectiveTemplate,
        customSynonyms,
        aiConfig
      );

      // Post-read offline Mini Brain normalization:
      // 1) Separate Branch Code ("1894") and Branch Name ("CHOWK AZAM") cleanly
      // 2) Prefer Current/Present Address and split at Tehsil/District into Line 1 + Line 2
      const combinedBranchSource =
        nextRowValues.branch ||
        nextRowValues.branch_name ||
        nextRowValues.branch_code ||
        "";
      const splitBranch = splitBranchCodeAndName(combinedBranchSource);
      if (splitBranch.code) nextRowValues.branch_code = splitBranch.code;
      if (splitBranch.name) nextRowValues.branch_name = splitBranch.name;

      const preferredAddr = cleanAddressText(
        nextRowValues.present_address || nextRowValues.permanent_address || ""
      );
      const [addrLine1, addrLine2] = preferredAddr ? splitAddressIntoTwoLines(preferredAddr) : ["", ""];
      const hasLine2Field = enrichedFields.some((f) => {
        const tag = `${f.key} ${f.label}`.toLowerCase();
        const isForeign = /\b(business|bus\.?|company|firm|shop|office|employer|work|workplace|permanent|perm\.?|branch|bank)\b/.test(
          tag
        );
        return (
          !isForeign &&
          (f.key === "present_address_2" ||
            /\b(address|adress)\s*line\s*2\b/.test(tag) ||
            /^address[_\s]*2$/i.test(f.label.trim()))
        );
      });

      const nextFields = enrichedFields.map((f) => {
        if (f.key === "branch_code" && splitBranch.code) {
          return { ...f, value: splitBranch.code };
        }
        if (f.key === "branch_name" && splitBranch.name) {
          return { ...f, value: splitBranch.name };
        }
        const tag = `${f.key} ${f.label}`.toLowerCase();
        const isForeign = /\b(business|bus\.?|company|firm|shop|office|employer|work|workplace|permanent|perm\.?|branch|bank)\b/.test(
          tag
        );
        if (isForeign || !addrLine1) return f;

        const isLine1 =
          f.key === "present_address_1" ||
          /\b(address|adress)\s*line\s*1\b/.test(tag) ||
          /^address[_\s]*1$/i.test(f.label.trim()) ||
          (hasLine2Field && f.key === "present_address");
        const isLine2 =
          f.key === "present_address_2" ||
          /\b(address|adress)\s*line\s*2\b/.test(tag) ||
          /^address[_\s]*2$/i.test(f.label.trim());

        if (isLine1 && addrLine1) {
          nextRowValues[f.key] = addrLine1;
          return { ...f, value: addrLine1 };
        }
        if (isLine2 && addrLine2 && !f.value.trim()) {
          nextRowValues[f.key] = addrLine2;
          return { ...f, value: addrLine2, source: "mini-ai" as const };
        }
        return f;
      });

      const nextExtraction: ExtractionResult = {
        ...currentExtraction,
        rowValues: nextRowValues,
        fields: nextFields,
      };
      setCurrentExtraction(nextExtraction);
      setAiAuditResult(null);
      setSelectedFieldKeys(
        computeAutoSelectedFieldKeys(
          nextFields,
          effectiveWorkbook,
          autoSelectExcelOnly,
          activePacketFormSheetNames,
          packetType,
          excelOrderedFields
        )
      );

      syncActiveBatchItem(nextExtraction);

      setActivityLog((prev) =>
        appendActivity(
          prev,
          "ai-read",
          `Offline Semantic AI read "${currentPdf.fileName}" (${updatedCount} fields updated)`,
          currentPdf.fileName
        )
      );
      setBatchNotice(
        `Offline AI Re-Read updated ${updatedCount} ${updatedCount === 1 ? "field" : "fields"}${
          result.summary ? ` — ${result.summary}` : "."
        }`
      );
    } catch (err) {
      setLastError(err instanceof Error ? err.message : "Offline AI Re-Read failed.");
    } finally {
      setIsAiReading(false);
    }
  };

  const handleDeepRescueFields = () => {
    if (!currentPdf || !currentExtraction) return;
    const rescueMap = runValueContextRescue(
      currentPdf,
      currentExtraction.fields,
      effectiveTemplate,
      customSynonyms,
      { ...aiConfig, valueContextRescue: true }
    );
    const enriched = enrichPreviewSuggestions(
      currentPdf,
      currentExtraction.fields.map((f) =>
        rescueMap[f.key] ? { ...f, aiSuggestion: rescueMap[f.key] } : f
      ),
      effectiveTemplate,
      customSynonyms,
      { ...aiConfig, ocrDigitRepair: true, valueContextRescue: true }
    );
    const count = enriched.filter((f) => Boolean(f.aiSuggestion)).length;
    const nextExtraction: ExtractionResult = { ...currentExtraction, fields: enriched };
    setCurrentExtraction(nextExtraction);
    syncActiveBatchItem(nextExtraction);
    setBatchNotice(
      count > 0
        ? `Deep Rescue found ${count} 1-click preview ${count === 1 ? "suggestion" : "suggestions"} — review & click Apply on any field.`
        : "Deep Rescue scanned all remaining PDF boxes — blank fields match no unmapped text."
    );
  };

  const handleApplyFieldSuggestion = (fieldKey: string) => {
    if (!currentExtraction) return;
    const target = currentExtraction.fields.find((f) => f.key === fieldKey);
    const sug = target?.aiSuggestion;
    if (!target || !sug) return;

    handleUpdateFieldValue(fieldKey, sug.suggestedValue, {
      sourceLabel: sug.sourceLabel,
      page: sug.page,
      normX: sug.normX,
      normY: sug.normY,
      normW: sug.normW,
      normH: sug.normH,
    });
    setSelectedFieldKeys((prev) => new Set([...prev, fieldKey]));
    setBatchNotice(`Applied suggestion for "${target.label}".`);
  };

  const handleDismissFieldSuggestion = (fieldKey: string) => {
    if (!currentExtraction) return;
    setCurrentExtraction({
      ...currentExtraction,
      fields: currentExtraction.fields.map((f) =>
        f.key === fieldKey ? { ...f, aiSuggestion: undefined } : f
      ),
    });
  };

  const handleAddCustomSynonym = (phrase: string, targetKey: string, targetLabel: string) => {
    setCustomSynonyms((prev) =>
      upsertCustomSynonym(prev, {
        phrase,
        targetKey,
        targetLabel,
        origin: "manual",
      }).list
    );
    setBatchNotice(`Saved custom synonym "${phrase}" → "${targetLabel}".`);
  };

  const handleDeleteCustomSynonym = (id: string) => {
    setCustomSynonyms((prev) => prev.filter((s) => s.id !== id));
  };

  const handleUndoLastLearn = () => {
    if (!lastLearnedUndo) return;
    setAutoLearnCandidates(lastLearnedUndo.previousCandidates);
    setLearnedRules(lastLearnedUndo.previousRules);
    setCustomSynonyms(lastLearnedUndo.previousSynonyms);
    setTemplates(lastLearnedUndo.previousTemplates);
    setBatchNotice(`Undid auto-learn: ${lastLearnedUndo.description}.`);
    setLastLearnedUndo(null);
  };

  const handleUndoLastFieldEdit = () => {
    if (!lastFieldUndo) return;
    setCurrentExtraction(lastFieldUndo.extraction);
    syncActiveBatchItem(lastFieldUndo.extraction);
    setSelectedFieldKeys(
      new Set(
        lastFieldUndo.extraction.fields
          .filter((f) => f.value.trim() !== "")
          .map((f) => f.key)
      )
    );
    setBatchNotice(`Reverted change to "${lastFieldUndo.label}".`);
    setLastFieldUndo(null);
  };

  useEffect(() => {
    if (!batchNotice) return;
    const t = window.setTimeout(() => setBatchNotice(null), 5000);
    return () => window.clearTimeout(t);
  }, [batchNotice]);

  useEffect(() => {
    if (!workbookNotice) return;
    const t = window.setTimeout(() => setWorkbookNotice(null), 5000);
    return () => window.clearTimeout(t);
  }, [workbookNotice]);

  const handleAiAuditRecord = () => {
    if (!currentPdf || !currentExtraction) return;
    setIsAiAuditing(true);
    setLastError(null);
    try {
      const audit = offlineAuditRecord(effectiveTemplate.name, currentExtraction.rowValues, {
        packetType,
        memory: brainMemory,
      });
      setAiAuditResult(audit);
      setActivityLog((prev) =>
        appendActivity(
          prev,
          "ai-audit",
          `Offline Mini Brain checked "${currentPdf.fileName}" (${audit.findings.length} ${
            audit.findings.length === 1 ? "finding" : "findings"
          })`,
          currentPdf.fileName
        )
      );
    } catch (err) {
      setLastError(err instanceof Error ? err.message : "Offline AI Check failed.");
    } finally {
      setIsAiAuditing(false);
    }
  };

  const handleApplyAiSuggestion = (fieldKey: string, suggestedValue: string) => {
    handleUpdateFieldValue(fieldKey, suggestedValue);
    setAiAuditResult((prev) =>
      prev
        ? {
            ...prev,
            findings: prev.findings.filter(
              (f) =>
                !(
                  f.fieldKey === fieldKey &&
                  (f.suggestedValue === suggestedValue || (f.action === "clear" && suggestedValue === ""))
                )
            ),
          }
        : null
    );
    setBatchNotice(
      suggestedValue
        ? `Applied offline Mini Brain suggestion for "${fieldKey}".`
        : `Cleared mistaken value in "${fieldKey}".`
    );
  };

  const handleApplyAllAiSuggestions = () => {
    if (!currentExtraction || !aiAuditResult) return;
    const fixes = aiAuditResult.findings.filter(
      (f) => f.fieldKey && (f.suggestedValue || f.action === "clear")
    );
    if (fixes.length === 0) return;
    setLastFieldUndo({
      extraction: currentExtraction,
      label: `${fixes.length} AI ${fixes.length === 1 ? "fix" : "fixes"}`,
    });
    const fixMap = new Map<string, string>();
    for (const f of fixes) {
      if (!fixMap.has(f.fieldKey)) {
        fixMap.set(f.fieldKey, f.action === "clear" ? "" : f.suggestedValue);
      }
    }
    const nextFields = currentExtraction.fields.map((field) => {
      const nextVal = fixMap.get(field.key);
      return nextVal !== undefined
        ? { ...field, value: nextVal, source: "mini-ai" as const, confidence: Math.max(field.confidence ?? 0, 95) }
        : field;
    });
    const nextRowValues = { ...currentExtraction.rowValues };
    fixMap.forEach((val, key) => {
      nextRowValues[key] = val;
    });
    const nextExtraction: ExtractionResult = {
      ...currentExtraction,
      fields: nextFields,
      rowValues: nextRowValues,
    };
    setCurrentExtraction(nextExtraction);
    syncActiveBatchItem(nextExtraction);
    setSelectedFieldKeys(
      new Set(nextFields.filter((f) => f.value.trim() !== "").map((f) => f.key))
    );
    setAiAuditResult((prev) =>
      prev
        ? {
            ...prev,
            findings: prev.findings.filter((f) => !(f.suggestedValue && f.fieldKey)),
          }
        : null
    );
    setBatchNotice(`Applied ${fixMap.size} offline AI ${fixMap.size === 1 ? "fix" : "fixes"}.`);
  };

  const handleSplitAddressFields = () => {
    if (!currentExtraction) return;
    const rawFullPresent = (currentExtraction.rowValues.present_address || "").trim();
    const rawLine1 = (
      currentExtraction.rowValues.present_address_1 ||
      currentExtraction.rowValues.excel_address_line_1 ||
      ""
    ).trim();
    const rawPerm = (currentExtraction.rowValues.permanent_address || "").trim();
    const existingLine2 = currentExtraction.fields.find(
      (f) => f.key === "present_address_2" || isPresentAddressLine2Label(f.label)
    );
    const line2Val = (
      existingLine2?.value ||
      currentExtraction.rowValues.present_address_2 ||
      currentExtraction.rowValues.excel_address_line_2 ||
      ""
    ).trim();
    const combinedFromParts =
      rawLine1 && line2Val && !rawLine1.toLowerCase().includes(line2Val.toLowerCase())
        ? `${rawLine1} ${line2Val}`
        : rawLine1;
    const sourceRaw = cleanAddressText(
      rawFullPresent && (!rawLine1 || rawFullPresent.length >= combinedFromParts.length)
        ? rawFullPresent
        : combinedFromParts || rawPerm
    );
    if (!sourceRaw) {
      setBatchNotice("No Current or Permanent address text found to split.");
      return;
    }

    const [line1, line2] = splitAddressIntoTwoLines(sourceRaw, 52, true);
    const nextRowValues = { ...currentExtraction.rowValues };
    const touchedKeys: string[] = [];

    if (line1) {
      nextRowValues.present_address_1 = line1;
      touchedKeys.push("present_address_1");
    }
    if (line2) {
      nextRowValues.present_address_2 = line2;
      touchedKeys.push("present_address_2");
    }

    const hasExplicitLine1 = currentExtraction.fields.some(
      (f) => f.key === "present_address_1" || isPresentAddressLine1Label(f.label)
    );
    const hasExplicitLine2 =
      Boolean(existingLine2) ||
      excelOrderedFields.some(
        (s) => s.fieldKey === "present_address_2" || isPresentAddressLine2Label(s.header)
      );

    const nextFields = currentExtraction.fields.map((f) => {
      const tag = `${f.key} ${f.label}`.toLowerCase();
      const isForeign = /\b(business|bus\.?|company|firm|shop|store|office|employer|work|workplace|permanent|perm\.?|branch|bank)\b/.test(
        tag
      );
      if (isForeign) return f;

      const isLine1 =
        f.key === "present_address_1" ||
        isPresentAddressLine1Label(f.label) ||
        (!hasExplicitLine1 && hasExplicitLine2 && f.key === "present_address");
      const isLine2 =
        f.key === "present_address_2" ||
        isPresentAddressLine2Label(f.label);

      if (isLine1 && line1) {
        nextRowValues[f.key] = line1;
        touchedKeys.push(f.key);
        return {
          ...f,
          value: line1,
          source: "mini-ai" as const,
          aiReason: line2 ? "Split Current Address → Line 1" : "Cleaned Current Address",
        };
      }
      if (isLine2 && line2) {
        nextRowValues[f.key] = line2;
        touchedKeys.push(f.key);
        return {
          ...f,
          value: line2,
          source: "mini-ai" as const,
          aiReason: "Split Tehsil/District → Line 2",
        };
      }
      return f;
    });

    const nextExtraction: ExtractionResult = {
      ...currentExtraction,
      fields: nextFields,
      rowValues: nextRowValues,
    };
    setCurrentExtraction(nextExtraction);
    syncActiveBatchItem(nextExtraction);
    if (touchedKeys.length > 0) {
      setSelectedFieldKeys((prev) => new Set([...prev, ...touchedKeys]));
    }
    setBatchNotice(
      line2
        ? `Split Current Address → Line 1: "${line1}" | Line 2: "${line2}"`
        : `Cleaned Current Address: "${line1}" (too short to break into two lines).`
    );
  };

  const handleSplitBranchFields = () => {
    if (!currentExtraction) return;
    const rawBranch =
      currentExtraction.rowValues.branch ||
      currentExtraction.rowValues.branch_name ||
      currentExtraction.rowValues.branch_code ||
      currentExtraction.fields.find((f) => /\bbranch\b/i.test(f.label) && f.value.trim())?.value ||
      "";
    if (!rawBranch.trim()) {
      setBatchNotice("No Branch value found to split into Code & Name.");
      return;
    }

    const parsed = splitBranchCodeAndName(rawBranch);
    const split = {
      code: parsed.code || (currentExtraction.rowValues.branch_code ?? "").trim(),
      name: parsed.name || (currentExtraction.rowValues.branch_name ?? "").trim(),
    };
    if (!parsed.code && !parsed.name) {
      setBatchNotice(`Could not find a separate Branch Code & Name inside "${rawBranch}".`);
      return;
    }

    const nextRowValues = { ...currentExtraction.rowValues };
    const touchedKeys: string[] = [];
    if (split.code) nextRowValues.branch_code = split.code;
    if (split.name) nextRowValues.branch_name = split.name;

    const nextFields = currentExtraction.fields.map((f) => {
      const lblLow = `${f.key} ${f.label}`.toLowerCase();
      const isCode =
        f.key === "branch_code" ||
        (/\b(branch|br\.?)\s*(code|cd)\b/i.test(lblLow) && !/\bname\b/i.test(lblLow));
      const isName =
        f.key === "branch_name" ||
        (/\b(branch|br\.?)\s*name\b/i.test(lblLow) && !/\b(code|cd|address|adress)\b/i.test(lblLow));

      if (isCode && split.code) {
        nextRowValues[f.key] = split.code;
        touchedKeys.push(f.key);
        return { ...f, value: split.code, source: "mini-ai" as const, aiReason: "Separated Branch Code" };
      }
      if (isName && split.name) {
        nextRowValues[f.key] = split.name;
        touchedKeys.push(f.key);
        return { ...f, value: split.name, source: "mini-ai" as const, aiReason: "Separated Branch Name" };
      }
      return f;
    });

    const nextExtraction: ExtractionResult = {
      ...currentExtraction,
      fields: nextFields,
      rowValues: nextRowValues,
    };
    setCurrentExtraction(nextExtraction);
    syncActiveBatchItem(nextExtraction);
    if (touchedKeys.length > 0) {
      setSelectedFieldKeys((prev) => new Set([...prev, ...touchedKeys]));
    }
    setBatchNotice(
      `Split Branch → Code: "${split.code || "—"}" · Name: "${split.name || "—"}"`
    );
  };

  const handleNormalizeCurrentFields = () => {
    if (!currentExtraction) return;
    let changedCount = 0;
    const nextFields = currentExtraction.fields.map((field) => {
      if (!field.value.trim()) return field;
      const normalized = normalizeBankingFieldValue(field.key, field.value, field.type);
      if (normalized !== field.value) {
        changedCount += 1;
        return { ...field, value: normalized };
      }
      return field;
    });
    if (changedCount === 0) {
      setBatchNotice("All extracted fields are already cleanly formatted.");
      return;
    }
    const nextRowValues: Record<string, string> = {};
    for (const f of nextFields) nextRowValues[f.key] = f.value;
    const nextExtraction: ExtractionResult = {
      ...currentExtraction,
      fields: nextFields,
      rowValues: nextRowValues,
    };
    setCurrentExtraction(nextExtraction);
    syncActiveBatchItem(nextExtraction);
    setBatchNotice(
      `Cleaned & formatted ${changedCount} ${changedCount === 1 ? "field" : "fields"} (CNIC, dates, casing, addresses & Urdu spacing).`
    );
  };

  const handleAiMapColumns = () => {
    if (!effectiveWorkbook) return;
    const masterSheet = effectiveWorkbook.sheets.find(
      (s) => s.name === effectiveWorkbook.masterSheetName
    );
    if (!masterSheet) return;
    setIsAiMapping(true);
    setWorkbookError(null);
    setWorkbookNotice(null);
    try {
      const mappings = offlineSmartMapWorkbook(
        masterSheet.columns,
        effectiveTemplate,
        learnedRules,
        customSynonyms
      );
      const validKeys = new Set(effectiveTemplate.fields.map((f) => f.key));
      const mapByLetter = new Map(
        mappings
          .filter((m) => m.letter && m.fieldKey && validKeys.has(m.fieldKey))
          .map((m) => [m.letter.toUpperCase(), m])
      );

      let mappedCount = 0;
      const updatedProfile: WorkbookProfile = {
        ...effectiveWorkbook,
        sheets: effectiveWorkbook.sheets.map((s) =>
          s.name !== masterSheet.name
            ? s
            : {
                ...s,
                columns: s.columns.map((c) => {
                  if (c.isFormulaColumn) return c;
                  const hit = mapByLetter.get(c.letter.toUpperCase());
                  if (!hit) return c;
                  mappedCount += 1;
                  return {
                    ...c,
                    mappedFieldKey: hit.fieldKey,
                    confidence: Math.round(Math.max(1, Math.min(100, hit.confidence || 85))),
                  };
                }),
              }
        ),
      };
      handleUpdateWorkbookProfile(updatedProfile);
      setActivityLog((prev) =>
        appendActivity(
          prev,
          "ai-mapped",
          `Offline Semantic AI studied "${masterSheet.name}" in "${effectiveWorkbook.fileName}" (${mappedCount} columns mapped)`,
          effectiveWorkbook.fileName
        )
      );
      setWorkbookNotice(
        `Offline Semantic AI mapped ${mappedCount} ${mappedCount === 1 ? "column" : "columns"} in "${masterSheet.name}". Formula columns remained locked.`
      );
    } catch (err) {
      setWorkbookError(err instanceof Error ? err.message : "Offline AI Study Columns failed.");
    } finally {
      setIsAiMapping(false);
    }
  };

  const handleCommitCurrentRow = () => {
    if (!currentExtraction || !currentPdf) return;
    const filteredValues: Record<string, string> = {};
    for (const f of effectiveTemplate.fields) {
      filteredValues[f.key] = selectedFieldKeys.has(f.key)
        ? currentExtraction.rowValues[f.key] ?? ""
        : "";
    }
    const newRow: MasterRow = {
      id: `row-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      templateId: activeTemplate.id,
      sourceFile: currentPdf.fileName,
      addedAt: new Date().toISOString(),
      pageCount: currentPdf.pageCount,
      values: filteredValues,
    };
    setRows((prev) => [...prev, newRow]);
    setBatchNotice(`Added row (${selectedFieldKeys.size} selected fields) from ${currentPdf.fileName}.`);
  };

  // --- Offline Excel Workbook Study & Surgical Fill Handlers ---
  const handleUploadWorkbook = useCallback(
    async (file: File) => {
      if (!file.name.toLowerCase().endsWith(".xlsx")) {
        setWorkbookError("Please select an .xlsx Excel workbook (modern format preserves all sheets & styles).");
        return;
      }
      setIsStudyingWorkbook(true);
      setWorkbookError(null);
      setWorkbookNotice(null);
      setTaskProgress({
        active: true,
        label: "Studying Excel workbook",
        detail: `Reading ${file.name}...`,
        percent: 5,
      });
      try {
        const buffer = await file.arrayBuffer();
        const profile = await analyzeExcelWorkbook(
          file.name,
          buffer,
          activeTemplate,
          undefined,
          undefined,
          (p) => {
            setTaskProgress({
              active: true,
              label: "Studying Excel workbook",
              detail: p.detail,
              percent: p.percent,
              current: p.current,
              total: p.total,
            });
          },
          customSynonyms
        );
        const vaultMeta = await saveWorkbookBuffer(profile.id, buffer, file.name);
        const protectedProfile: WorkbookProfile = {
          ...profile,
          formSheetsReadOnly: true,
          updateFormDirectSlots: false,
          originalSha256: vaultMeta.originalSha256,
          workingCopyPath: vaultMeta.workingCopyPath,
          workingCopyStorage: vaultMeta.workingCopyStorage,
        };
        setWorkbookProfiles((prev) => [protectedProfile, ...prev]);
        setActiveWorkbookId(protectedProfile.id);
        const otherCount = Math.max(0, protectedProfile.sheets.length - 1);
        setWorkbookNotice(
          `Copied "${file.name}" into app working vault (original master untouched). Master sheet "${protectedProfile.masterSheetName}" editable; ${otherCount} other ${otherCount === 1 ? "sheet" : "sheets"} locked read-only.`
        );
      } catch (err) {
        setWorkbookError(
          err instanceof Error ? err.message : "Could not study the selected Excel workbook."
        );
      } finally {
        window.setTimeout(() => setTaskProgress(null), 160);
        setIsStudyingWorkbook(false);
      }
    },
    [activeTemplate, customSynonyms]
  );

  const handleDeleteWorkbook = async (id: string) => {
    await deleteWorkbookBuffer(id);
    setWorkbookProfiles((prev) => {
      const remaining = prev.filter((p) => p.id !== id);
      if (activeWorkbookId === id) {
        setActiveWorkbookId(remaining[0]?.id || null);
      }
      return remaining;
    });
  };

  const handleClearAllWorkspaceData = async () => {
    const ids = workbookProfiles.map((p) => p.id);
    await clearAllSavedWorkspaceData(ids);
    setWorkbookProfiles([]);
    setActiveWorkbookId(null);
    setRows([]);
    setRawLogs([]);
    setBatchItems([]);
    setActivityLog([]);
    setLearnedRules([]);
    setAutoLearnCandidates([]);
    setCustomSynonyms([]);
    setBoxLayoutProfiles([]);
    setBrainMemory({ blockedMappings: [], valueRoles: [] });
    setCurrentPdf(null);
    setCurrentExtraction(null);
    setCurrentBatchItemId(null);
    setSelectedFieldKeys(new Set());
    setLockedExcelCellRefs(new Set());
    setExcludedPdfCellRefs(new Set());
    setAiAuditResult(null);
    setWorkbookAuditResult(null);
    setWorkbookError(null);
    setWorkbookNotice("Workspace cleared. Ready for fresh uploads.");
  };

  const handleUpdateWorkbookProfile = (next: WorkbookProfile) => {
    // Auto-learn manually corrected Excel column headers so future workbooks map accurately
    const prevProfile = workbookProfiles.find((p) => p.id === next.id);
    if (prevProfile) {
      const prevMaster = prevProfile.sheets.find((s) => s.name === prevProfile.masterSheetName);
      const nextMaster = next.sheets.find((s) => s.name === next.masterSheetName);
      if (prevMaster && nextMaster) {
        for (const col of nextMaster.columns) {
          const before = prevMaster.columns.find((c) => c.index === col.index);
          if (
            before &&
            col.mappedFieldKey &&
            col.mappedFieldKey !== before.mappedFieldKey &&
            col.header.trim().length >= 2
          ) {
            const targetField = activeTemplate.fields.find((f) => f.key === col.mappedFieldKey);
            const targetLabel = targetField?.label || col.mappedFieldKey;
            setCustomSynonyms((prevSyns) =>
              upsertCustomSynonym(prevSyns, {
                phrase: col.header,
                targetKey: col.mappedFieldKey,
                targetLabel,
                origin: "excel-header",
              }).list
            );
          }
        }
      }
    }
    setWorkbookProfiles((prev) => prev.map((p) => (p.id === next.id ? next : p)));
  };

  const handleChangeMasterSheet = async (sheetName: string) => {
    if (!activeWorkbook) return;
    setIsStudyingWorkbook(true);
    setWorkbookError(null);
    setTaskProgress({
      active: true,
      label: "Re-studying Master Sheet",
      detail: `Switching to "${sheetName}"...`,
      percent: 6,
    });
    try {
      const buffer = await loadWorkbookBuffer(activeWorkbook.id);
      if (!buffer) throw new Error("Stored workbook file is missing. Please upload it again.");
      const updated = await reanalyzeWorkbookWithOptions(
        activeWorkbook,
        buffer,
        activeTemplate,
        sheetName,
        (p) => {
          setTaskProgress({
            active: true,
            label: "Re-studying Master Sheet",
            detail: p.detail,
            percent: p.percent,
            current: p.current,
            total: p.total,
          });
        },
        customSynonyms
      );
      handleUpdateWorkbookProfile(updated);
      setWorkbookNotice(`Switched Master Sheet to "${sheetName}" and re-studied column mappings.`);
    } catch (err) {
      setWorkbookError(err instanceof Error ? err.message : "Could not switch Master Sheet.");
    } finally {
      window.setTimeout(() => setTaskProgress(null), 160);
      setIsStudyingWorkbook(false);
    }
  };

  const handleRestudyWorkbook = async () => {
    if (!activeWorkbook) return;
    setIsStudyingWorkbook(true);
    setWorkbookError(null);
    setTaskProgress({
      active: true,
      label: "Re-studying Excel workbook",
      detail: activeWorkbook.fileName,
      percent: 6,
    });
    try {
      const buffer = await loadWorkbookBuffer(activeWorkbook.id);
      if (!buffer) throw new Error("Stored workbook file is missing. Please upload it again.");
      const updated = await reanalyzeWorkbookWithOptions(
        activeWorkbook,
        buffer,
        activeTemplate,
        undefined,
        (p) => {
          setTaskProgress({
            active: true,
            label: "Re-studying Excel workbook",
            detail: p.detail,
            percent: p.percent,
            current: p.current,
            total: p.total,
          });
        },
        customSynonyms
      );
      handleUpdateWorkbookProfile(updated);
      setWorkbookNotice(`Re-studied "${activeWorkbook.fileName}" against "${activeTemplate.name}".`);
    } catch (err) {
      setWorkbookError(err instanceof Error ? err.message : "Could not re-study workbook.");
    } finally {
      window.setTimeout(() => setTaskProgress(null), 160);
      setIsStudyingWorkbook(false);
    }
  };

  const [hasNativeExcel, setHasNativeExcel] = useState(false);

  useEffect(() => {
    const api =
      typeof window !== "undefined"
        ? (window as unknown as {
            sheetBridgeDesktop?: {
              isElectron?: boolean;
              checkExcelAvailable?: () => Promise<{ available?: boolean }>;
            };
          }).sheetBridgeDesktop
        : undefined;
    if (!api?.isElectron || typeof api.checkExcelAvailable !== "function") return;
    api
      .checkExcelAvailable()
      .then((res) => setHasNativeExcel(Boolean(res?.available)))
      .catch(() => setHasNativeExcel(false));
  }, []);

  const handleFillWorkbook = async (opts: {
    mode: "auto" | "append";
    keepUpdatingWorkbook: boolean;
    autoExportExcelPdf?: boolean;
    downloadWorkbook?: boolean;
    navigateToPreview?: boolean;
    overrideSelectedFieldKeys?: Set<string>;
  }) => {
    if (!effectiveWorkbook || !currentExtraction) return;
    const effectiveSelectedKeys = opts.overrideSelectedFieldKeys ?? selectedFieldKeys;
    setIsFillingWorkbook(true);
    setWorkbookError(null);
    setWorkbookNotice(null);
    setLastError(null);
    setTaskProgress({
      active: true,
      label: "Filling Excel Data Sheet",
      detail: `Preparing ${effectiveWorkbook.fileName}...`,
      percent: 4,
    });
    try {
      const buffer = await loadWorkbookBuffer(effectiveWorkbook.id);
      if (!buffer) throw new Error("Stored workbook file is missing. Please re-upload your .xlsx file.");
      const detectedRow =
        opts.mode === "auto"
          ? await detectPrimaryFormulaSourceRow(buffer, effectiveWorkbook)
          : null;
      const res = await fillWorkbookSurgically(
        {
          profile: effectiveWorkbook,
          sourceBuffer: buffer,
          extractedValues: currentExtraction.rowValues,
          selectedFieldKeys: effectiveSelectedKeys,
          mode: detectedRow ? "update" : opts.mode,
          targetRowOverride: detectedRow ?? undefined,
          template: effectiveTemplate,
          customSynonyms,
          enableLabelValueCells: true,
          packetType,
          activeFormSheetNames: activePacketFormSheetNames,
          blockedMappings: brainMemory.blockedMappings,
          lockedExcelCellRefs,
          excludedPdfCellRefs,
        },
        (p) => {
          setTaskProgress({
            active: true,
            label: "Filling Excel Data Sheet",
            detail: p.detail,
            percent: p.percent,
            current: p.current,
            total: p.total,
          });
        }
      );

      // Run offline Mini Brain Excel & Form context audit on the actual written cells
      setWorkbookAuditResult(
        auditWorkbookFillWithMiniBrain({
          profile: effectiveWorkbook,
          extractedValues: currentExtraction.rowValues,
          selectedFieldKeys: effectiveSelectedKeys,
          writtenChanges: res.writtenChanges,
          packetType,
          activeFormSheetNames: activePacketFormSheetNames,
          memory: brainMemory,
        })
      );

      if (opts.keepUpdatingWorkbook !== false) {
        await saveWorkbookBuffer(effectiveWorkbook.id, res.buffer, effectiveWorkbook.fileName);
      }

      const logEntry = {
        id: `wfl-${Date.now()}`,
        pdfName: currentExtraction.fileName,
        mode: res.mode,
        sheetName: res.sheetName,
        rowNumber: res.rowNumber,
        updatedCells: res.updatedCells,
        formCellsUpdated: res.formCellsUpdated,
        filledAt: new Date().toISOString(),
      };
      handleUpdateWorkbookProfile({
        ...effectiveWorkbook,
        formSheetsReadOnly: true,
        updateFormDirectSlots: false,
        lastUpdatedAt: logEntry.filledAt,
        fillHistory: [logEntry, ...effectiveWorkbook.fillHistory].slice(0, 30),
      });

      const outFileName = getOutputWorkbookFileName(effectiveWorkbook.fileName);
      if (opts.downloadWorkbook === true) {
        await downloadExcelBuffer(res.buffer, outFileName);
      }

      let summary =
        res.updatedCells === 0
          ? `Warning: 0 cells were updated in "${res.sheetName}". Make sure matching rows are checked on BOTH Excel and PDF sides before filling.`
          : opts.downloadWorkbook === true
          ? `${res.mode === "update" ? "Updated" : "Added"} row ${res.rowNumber} in "${res.sheetName}" (${res.updatedCells} cells) → downloaded "${outFileName}". Unchecked cells preserved; ${res.untouchedSheets.length} form ${res.untouchedSheets.length === 1 ? "sheet" : "sheets"} read-only.`
          : `Filled row ${res.rowNumber} in "${res.sheetName}" (${res.updatedCells} checked cells updated; unchecked Excel values preserved). Open Forms Preview to inspect, print, PDF, or export .xlsx.`;

      if (res.updatedCells === 0) {
        setWorkbookError(summary);
      }

      const desktopApi =
        typeof window !== "undefined"
          ? (window as unknown as {
              sheetBridgeDesktop?: {
                isElectron?: boolean;
                exportPdfNativeExcel?: (payload: {
                  data: Uint8Array;
                  fileName: string;
                  sheetNames: string[];
                  autoSaveInExportsDir?: boolean;
                }) => Promise<{ saved: boolean; filePath?: string; error?: string }>;
              };
            }).sheetBridgeDesktop
          : undefined;

      if (
        opts.autoExportExcelPdf &&
        desktopApi?.isElectron &&
        typeof desktopApi.exportPdfNativeExcel === "function"
      ) {
        setTaskProgress({
          active: true,
          label: "Exporting native Excel PDF",
          detail: "Running Microsoft Excel in background...",
          percent: 96,
        });
        const formSheets =
          activePacketFormSheetNames && activePacketFormSheetNames.size > 0
            ? Array.from(activePacketFormSheetNames)
            : effectiveWorkbook.sheets
                .filter((s) => s.name !== effectiveWorkbook.masterSheetName)
                .map((s) => s.name);
        const suggestedPdf = getSuggestedPdfFilename(
          effectiveWorkbook.fileName,
          currentExtraction.rowValues.name_as_per_cnic ||
            currentExtraction.rowValues.title_of_account ||
            currentExtraction.fileName
        );
        const pdfRes = await desktopApi.exportPdfNativeExcel({
          data: new Uint8Array(res.buffer),
          fileName: suggestedPdf,
          sheetNames: formSheets,
          autoSaveInExportsDir: true,
        });
        if (pdfRes.saved) {
          summary += ` Auto-exported native Excel PDF: ${pdfRes.filePath || suggestedPdf}.`;
          setActivityLog((prev) =>
            appendActivity(prev, "forms-pdf-exported", `Auto-exported native Excel PDF (${formSheets.length} sheets)`, suggestedPdf)
          );
        } else if (pdfRes.error) {
          setWorkbookError(`Workbook saved, but native Excel PDF auto-export failed: ${pdfRes.error}`);
        }
      }

      setWorkbookNotice(summary);
      setBatchNotice(summary);

      if (opts.navigateToPreview !== false && opts.downloadWorkbook !== true) {
        setFocusRecordRequest({ id: "current-pdf", nonce: Date.now() });
        setView("forms");
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : "Could not fill Excel workbook.";
      setWorkbookError(msg);
      setLastError(msg);
    } finally {
      window.setTimeout(() => setTaskProgress(null), 160);
      setIsFillingWorkbook(false);
    }
  };

  const handleAiFixLabelsFromForms = async () => {
    if (!effectiveWorkbook) return;
    setIsAiReading(true);
    setWorkbookError(null);
    try {
      const buffer = await loadWorkbookBuffer(effectiveWorkbook.id);
      if (!buffer) {
        setWorkbookError("Stored workbook file is missing. Please re-upload your .xlsx file.");
        return;
      }
      const prevMaster = effectiveWorkbook.sheets.find(
        (s) => s.name === effectiveWorkbook.masterSheetName
      );
      const prevMap = new Map<string, string>();
      for (const col of prevMaster?.columns ?? []) {
        prevMap.set(col.valueCellAddress || `idx:${col.index}`, col.mappedFieldKey || "");
      }
      const upgraded = await reanalyzeWorkbookWithOptions(
        effectiveWorkbook,
        buffer,
        effectiveTemplate,
        effectiveWorkbook.masterSheetName,
        undefined,
        customSynonyms
      );
      const nextMaster = upgraded.sheets.find((s) => s.name === upgraded.masterSheetName);
      let correctedCount = 0;
      for (const col of nextMaster?.columns ?? []) {
        const before = prevMap.get(col.valueCellAddress || `idx:${col.index}`) ?? "";
        if ((col.mappedFieldKey && col.mappedFieldKey !== before) || col.aiFormCorrected) {
          correctedCount += 1;
        }
      }
      handleUpdateWorkbookProfile(upgraded);
      if (currentPdf) {
        const synced = buildExcelAwareTemplate(activeTemplate, upgraded, customSynonyms).effectiveTemplate;
        const nextExt = extractFieldsFromDocument(currentPdf, synced, learnedRules, customSynonyms, aiConfig);
        setCurrentExtraction(nextExt);
        setSelectedFieldKeys(
          computeAutoSelectedFieldKeys(
            nextExt.fields,
            upgraded,
            autoSelectExcelOnly,
            activePacketFormSheetNames,
            packetType,
            excelOrderedFields
          )
        );
      }
      const msg =
        correctedCount > 0
          ? `Offline AI reviewed linked Form sheets & sections — improved ${correctedCount} Data sheet label ${correctedCount === 1 ? "mapping" : "mappings"}.`
          : `Offline AI verified all Data sheet labels against linked Form sheets and sections — no conflicts found.`;
      setBatchNotice(msg);
      setWorkbookNotice(msg);
    } catch (err) {
      setWorkbookError(err instanceof Error ? err.message : "Could not analyze Form sheet labels.");
    } finally {
      setIsAiReading(false);
    }
  };

  const handleRemapExcelColumn = (cellRef: string, newFieldKey: string) => {
    if (!effectiveWorkbook) return;
    const upperRef = cellRef.toUpperCase();
    let changedHeader = "";
    const nextSheets = effectiveWorkbook.sheets.map((sheet) => {
      if (sheet.name !== effectiveWorkbook.masterSheetName) return sheet;
      return {
        ...sheet,
        columns: sheet.columns.map((col) => {
          const isMatch =
            (col.valueCellAddress && col.valueCellAddress.toUpperCase() === upperRef) ||
            `${col.letter}${effectiveWorkbook.headerRow + 1}`.toUpperCase() === upperRef;
          if (!isMatch) return col;
          changedHeader = col.header;
          return {
            ...col,
            mappedFieldKey: newFieldKey,
            confidence: newFieldKey ? 100 : 0,
            section: classifyFieldSection(newFieldKey, col.header),
            aiFormCorrected: false,
          };
        }),
      };
    });
    const nextProfile: WorkbookProfile = {
      ...effectiveWorkbook,
      sheets: nextSheets,
      lastUpdatedAt: new Date().toISOString(),
    };
    handleUpdateWorkbookProfile(nextProfile);
    if (changedHeader && newFieldKey) {
      const targetField = effectiveTemplate.fields.find((f) => f.key === newFieldKey);
      const targetLabel = targetField?.label || newFieldKey.replace(/_/g, " ");
      const isBareHeader =
        /^(cnic|snic|nic|id|id\s*no|name|full\s*name|address|adress|addr|country|relationship|relation|rishta|father\s*name|mobile|phone|cell|contact|branch|city|date)$/i.test(
          changedHeader.trim()
        );
      const isScopedKey = /^(remitter_|remittance_|funds_provider_|funds_from$|next_of_kin_|alternate_mobile_no$|residence_phone$|office_phone$)/.test(
        newFieldKey
      );
      let nextSynonyms = customSynonyms;
      if (!(isBareHeader && isScopedKey)) {
        nextSynonyms = upsertCustomSynonym(customSynonyms, {
          phrase: changedHeader,
          targetKey: newFieldKey,
          targetLabel,
          origin: "manual",
        }).list;
        setCustomSynonyms(nextSynonyms);
      }
      if (currentPdf) {
        const synced = buildExcelAwareTemplate(activeTemplate, nextProfile, nextSynonyms).effectiveTemplate;
        const nextExt = extractFieldsFromDocument(currentPdf, synced, learnedRules, nextSynonyms, aiConfig);
        setCurrentExtraction(nextExt);
        setSelectedFieldKeys(
          computeAutoSelectedFieldKeys(
            nextExt.fields,
            nextProfile,
            autoSelectExcelOnly,
            activePacketFormSheetNames,
            packetType,
            excelOrderedFields
          )
        );
      }
      setBatchNotice(`Mapped "${changedHeader}" → "${targetLabel}" for this workbook.`);
    }
  };

  const handleExportWorkingWorkbook = async () => {
    if (!effectiveWorkbook) return;
    if (currentExtraction) {
      await handleFillWorkbook({
        mode: "auto",
        keepUpdatingWorkbook: true,
        downloadWorkbook: true,
        navigateToPreview: false,
      });
      return;
    }
    const buf = await loadWorkbookBuffer(effectiveWorkbook.id);
    if (!buf) {
      setWorkbookError("Stored workbook file is missing. Please re-upload your .xlsx file.");
      return;
    }
    const outFileName = getOutputWorkbookFileName(effectiveWorkbook.fileName);
    await downloadExcelBuffer(buf, outFileName);
    setWorkbookNotice(`Exported "${outFileName}".`);
  };

  const handleUpdateExistingRow = (rowId: string, selectedKeys: string[]) => {
    if (!currentExtraction || !currentPdf) return;
    const allowed = new Set(selectedKeys);
    setRows((prev) =>
      prev.map((row) => {
        if (row.id !== rowId) return row;
        const nextValues = { ...row.values };
        for (const k of allowed) {
          nextValues[k] = currentExtraction.rowValues[k] ?? "";
        }
        return {
          ...row,
          values: nextValues,
          sourceFile: currentPdf.fileName,
          updatedAt: new Date().toISOString(),
        };
      })
    );
    setBatchNotice(
      `Updated ${selectedKeys.length} selected ${selectedKeys.length === 1 ? "field" : "fields"} in existing Master Sheet row.`
    );
  };

  const handleUpdateCell = (rowId: string, fieldKey: string, value: string) => {
    setRows((prev) =>
      prev.map((row) =>
        row.id === rowId
          ? { ...row, values: { ...row.values, [fieldKey]: value } }
          : row
      )
    );
  };

  const handleAddBlankRow = () => {
    const emptyValues: Record<string, string> = {};
    for (const f of activeTemplate.fields) {
      emptyValues[f.key] = "";
    }
    setRows((prev) => [
      ...prev,
      {
        id: `row-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        templateId: activeTemplate.id,
        sourceFile: "Manual entry",
        addedAt: new Date().toISOString(),
        pageCount: 0,
        values: emptyValues,
      },
    ]);
  };

  const handleDuplicateRow = (rowId: string) => {
    const source = rows.find((r) => r.id === rowId);
    if (!source) return;
    const copy: MasterRow = {
      ...source,
      id: `row-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      sourceFile: `${source.sourceFile} (copy)`,
      addedAt: new Date().toISOString(),
      updatedAt: undefined,
      approvedAt: undefined,
      values: { ...source.values },
    };
    setRows((prev) => {
      const idx = prev.findIndex((r) => r.id === rowId);
      if (idx === -1) return [...prev, copy];
      const next = [...prev];
      next.splice(idx + 1, 0, copy);
      return next;
    });
  };

  const handleDeleteRow = (rowId: string) => {
    setRows((prev) => prev.filter((r) => r.id !== rowId));
  };

  const handleClearSheet = () => {
    setRows((prev) => prev.filter((r) => r.templateId !== activeTemplate.id));
  };

  const handleExportExcel = () => {
    exportMasterWorkbook(effectiveTemplate, activeTemplateRows, rawLogs);
  };

  const handleImportExcel = async (file: File) => {
    setLastError(null);
    try {
      const imported = await importExistingMasterSheet(file);
      setTemplates((prev) => [...prev, imported.template]);
      setRows((prev) => [...prev, ...imported.rows]);
      setActiveTemplateId(imported.template.id);
      setView("sheet");
      setBatchNotice(
        `Imported "${imported.sheetName}" from ${file.name} (${imported.template.fields.length} columns, ${imported.rows.length} rows).`
      );
    } catch (err) {
      setLastError(
        err instanceof Error ? err.message : "Could not read the selected Excel file."
      );
    }
  };

  const handleUpdateTemplate = (updated: SheetTemplate) => {
    setTemplates((prev) => prev.map((t) => (t.id === updated.id ? updated : t)));
    if (currentPdf && updated.id === activeTemplateId) {
      const synced = buildExcelAwareTemplate(
        updated,
        activeWorkbook,
        customSynonyms
      ).effectiveTemplate;
      setCurrentExtraction(
        extractFieldsFromDocument(currentPdf, synced, learnedRules, customSynonyms, aiConfig)
      );
    }
  };

  const handleCreateTemplate = () => {
    const id = `tpl-custom-${Date.now()}`;
    const newTpl: SheetTemplate = {
      id,
      name: `Custom Sheet ${templates.length + 1}`,
      sheetName: `Custom_${templates.length + 1}`,
      description: "Custom PDF extraction schema.",
      detectKeywords: [],
      isCustom: true,
      fields: [
        { id: `${id}-f1`, key: "document_no", label: "Document #", type: "text", required: true, anchors: ["document no", "reference", "ref #"], regex: "" },
        { id: `${id}-f2`, key: "date", label: "Date", type: "date", required: false, anchors: ["date"], regex: "" },
        { id: `${id}-f3`, key: "total", label: "Total", type: "currency", required: false, anchors: ["total", "amount"], regex: "" },
      ],
    };
    setTemplates((prev) => [...prev, newTpl]);
    setActiveTemplateId(id);
  };

  const handleDeleteTemplate = (id: string) => {
    if (templates.length <= 1) return;
    const remaining = templates.filter((t) => t.id !== id);
    setTemplates(remaining);
    setRows((prev) => prev.filter((r) => r.templateId !== id));
    if (activeTemplateId === id) {
      setActiveTemplateId(remaining[0].id);
    }
  };

  const handleResetDefaults = () => {
    setTemplates(DEFAULT_TEMPLATES);
    setActiveTemplateId(DEFAULT_TEMPLATES[0].id);
    setAiAuditResult(null);
    setLastLearnedUndo(null);
    setLastFieldUndo(null);
    if (currentPdf) {
      const syncedDefault = buildExcelAwareTemplate(
        DEFAULT_TEMPLATES[0],
        activeWorkbook,
        customSynonyms
      ).effectiveTemplate;
      const nextExt = extractFieldsFromDocument(
        currentPdf,
        syncedDefault,
        learnedRules,
        customSynonyms,
        aiConfig
      );
      setCurrentExtraction(nextExt);
      setSelectedFieldKeys(
        computeAutoSelectedFieldKeys(
          nextExt.fields,
          effectiveWorkbook,
          autoSelectExcelOnly,
          activePacketFormSheetNames,
          packetType,
          excelOrderedFields
        )
      );
    }
  };

  const handleDeleteLearnedRule = (id: string) => {
    setLearnedRules((prev) => prev.filter((r) => r.id !== id));
  };

  const handleClearLearnedRules = () => {
    setLearnedRules((prev) => prev.filter((r) => r.templateId !== activeTemplate.id));
  };

  const handleApproveCurrentRecord = () => {
    if (!currentPdf || !currentExtraction) return;
    const now = new Date().toISOString();
    setBatchItems((prev) => {
      if (currentBatchItemId) {
        return prev.map((item) =>
          item.id === currentBatchItemId
            ? {
                ...item,
                status: "approved",
                approvedAt: now,
                applicantRole,
                extractedValues: { ...currentExtraction.rowValues },
                extraction: currentExtraction,
              }
            : item
        );
      }
      return prev;
    });
    setActivityLog((prev) =>
      appendActivity(
        prev,
        "record-approved",
        `Approved "${currentPdf.fileName}" as ${applicantRole}`,
        currentExtraction.rowValues.account_number || currentPdf.fileName
      )
    );
    setBatchNotice(`Approved "${currentPdf.fileName}" (${applicantRole}) for Excel transfer.`);
  };

  const handleReviewBatchItem = (item: BatchQueueItem) => {
    if (item.pdfDoc && item.extraction) {
      setCurrentPdf(item.pdfDoc);
      setCurrentExtraction(item.extraction);
      setAiAuditResult(null);
      if (templates.some((t) => t.id === item.templateId)) {
        setActiveTemplateId(item.templateId);
      }
      setApplicantRole(item.applicantRole);
      setCurrentBatchItemId(item.id);
      setSelectedFieldKeys(
        computeAutoSelectedFieldKeys(
          item.extraction.fields,
          effectiveWorkbook,
          autoSelectExcelOnly,
          activePacketFormSheetNames,
          packetType,
          excelOrderedFields
        )
      );
      setExcludedPdfCellRefs(new Set());
      setView("extract");
    }
  };

  const handleReprintBatchItem = (item: BatchQueueItem) => {
    if (templates.some((t) => t.id === item.templateId)) {
      setActiveTemplateId(item.templateId);
    }
    setApplicantRole(item.applicantRole);
    setCurrentBatchItemId(item.id);
    setFocusRecordRequest({ id: `batch-${item.id}`, nonce: Date.now() });
    setView("forms");
  };

  const handleUpdateFormRecordField = (recordId: string, fieldKey: string, value: string) => {
    if ((recordId === "current" || recordId === "current-pdf") && currentExtraction) {
      const nextRowValues = { ...currentExtraction.rowValues, [fieldKey]: value };
      const nextFields = currentExtraction.fields.map((f) =>
        f.key === fieldKey ? { ...f, value, source: value.trim() ? ("manual" as const) : ("missing" as const) } : f
      );
      const nextExt: ExtractionResult = {
        ...currentExtraction,
        fields: nextFields,
        rowValues: nextRowValues,
      };
      setCurrentExtraction(nextExt);
      syncActiveBatchItem(nextExt);
      return;
    }

    if (recordId.startsWith("batch-")) {
      const batchId = recordId.slice("batch-".length);
      setBatchItems((prev) =>
        prev.map((item) => {
          if (item.id !== batchId) return item;
          const nextValues = { ...item.extractedValues, [fieldKey]: value };
          const nextExt = item.extraction
            ? {
                ...item.extraction,
                rowValues: nextValues,
                fields: item.extraction.fields.map((f) =>
                  f.key === fieldKey ? { ...f, value, source: value.trim() ? ("manual" as const) : ("missing" as const) } : f
                ),
              }
            : undefined;
          return {
            ...item,
            extractedValues: nextValues,
            extraction: nextExt,
          };
        })
      );
      return;
    }

    if (recordId.startsWith("row-")) {
      const rowId = recordId.slice("row-".length);
      setRows((prev) =>
        prev.map((r) =>
          r.id === rowId
            ? {
                ...r,
                updatedAt: new Date().toISOString(),
                values: { ...r.values, [fieldKey]: value },
              }
            : r
        )
      );
    }
  };

  const handleSaveBoxLayoutRect = useCallback(
    (rect: SavedBoxLayoutRect) => {
      if (!currentPdf) return;
      const { profiles, savedProfile } = upsertBoxRectIntoProfile(
        boxLayoutProfiles,
        currentPdf,
        rect
      );
      setBoxLayoutProfiles(profiles);
      setBatchNotice(
        `Saved "${rect.fieldLabel}" box into layout profile "${savedProfile.name}" (${savedProfile.boxes.length} ${savedProfile.boxes.length === 1 ? "box" : "boxes"}).`
      );
    },
    [currentPdf, boxLayoutProfiles]
  );

  const handleDeleteBoxLayoutProfile = useCallback((id: string) => {
    setBoxLayoutProfiles((prev) => deleteBoxLayoutProfile(prev, id));
  }, []);

  const handleApproveBatchItem = (id: string) => {
    const item = batchItems.find((b) => b.id === id);
    if (!item || !(item.hasTextLayer || item.ocrUsed)) return;
    setBatchItems((prev) =>
      prev.map((b) =>
        b.id === id ? { ...b, status: "approved", approvedAt: new Date().toISOString() } : b
      )
    );
    setActivityLog((prev) =>
      appendActivity(prev, "record-approved", `Approved "${item.fileName}" in Batch Register`, item.fileName)
    );
  };

  const handleApproveAllClean = () => {
    const now = new Date().toISOString();
    let count = 0;
    setBatchItems((prev) =>
      prev.map((b) => {
        if (b.status === "pending" && b.errorCount === 0 && (b.hasTextLayer || b.ocrUsed)) {
          count += 1;
          return { ...b, status: "approved", approvedAt: now };
        }
        return b;
      })
    );
    if (count > 0) {
      setActivityLog((prev) =>
        appendActivity(prev, "record-approved", `Approved ${count} validated records in Batch Register`)
      );
    }
  };

  const handleRemoveBatchItem = (id: string) => {
    setBatchItems((prev) => prev.filter((b) => b.id !== id));
    if (currentBatchItemId === id) setCurrentBatchItemId(null);
  };

  const handleUpdateBatchItemRole = (id: string, role: ApplicantRole) => {
    setBatchItems((prev) =>
      prev.map((b) => (b.id === id ? { ...b, applicantRole: role } : b))
    );
    if (currentBatchItemId === id) {
      setApplicantRole(role);
    }
  };

  const reviewableBatchItems = useMemo(
    () => batchItems.filter((b) => Boolean(b.pdfDoc && b.extraction)),
    [batchItems]
  );

  const batchPosition = useMemo(() => {
    if (!currentBatchItemId || reviewableBatchItems.length < 2) return undefined;
    const index = reviewableBatchItems.findIndex((b) => b.id === currentBatchItemId);
    if (index === -1) return undefined;
    return { index, total: reviewableBatchItems.length };
  }, [currentBatchItemId, reviewableBatchItems]);

  const handleStepBatch = (delta: -1 | 1) => {
    if (!batchPosition) return;
    const nextIdx = batchPosition.index + delta;
    if (nextIdx < 0 || nextIdx >= reviewableBatchItems.length) return;
    handleReviewBatchItem(reviewableBatchItems[nextIdx]);
  };

  const handleClearBatch = () => {
    setBatchItems([]);
    setCurrentBatchItemId(null);
  };

  const handleClearCurrentPdf = () => {
    setCurrentPdf(null);
    setCurrentExtraction(null);
    setCurrentBatchItemId(null);
    setAiAuditResult(null);
  };

  const handleClearAllApplicants = () => {
    setCurrentPdf(null);
    setCurrentExtraction(null);
    setCurrentBatchItemId(null);
    setAiAuditResult(null);
    setBatchItems([]);
    setRows((prev) => prev.filter((r) => r.templateId !== activeTemplate.id));
  };

  const handleTransferApprovedToSheet = () => {
    const approved = batchItems.filter((b) => b.status === "approved");
    if (approved.length === 0) return;
    const now = new Date().toISOString();
    const newRows: MasterRow[] = approved.map((item) => ({
      id: `row-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      templateId: item.templateId,
      sourceFile: item.fileName,
      addedAt: now,
      approvedAt: item.approvedAt || now,
      applicantRole: item.applicantRole,
      pageCount: item.pageCount,
      values: { ...item.extractedValues },
    }));
    setRows((prev) => [...prev, ...newRows]);
    const ids = new Set(approved.map((a) => a.id));
    setBatchItems((prev) =>
      prev.map((b) => (ids.has(b.id) ? { ...b, status: "transferred", transferredAt: now } : b))
    );
    setActivityLog((prev) =>
      appendActivity(prev, "batch-transferred", `Added ${approved.length} approved records to Master Sheet`)
    );
    setBatchNotice(`Transferred ${approved.length} approved records into Master Sheet.`);
  };

  const handleTransferApprovedToWorkbook = async () => {
    if (!effectiveWorkbook) return;
    const approved = batchItems.filter((b) => b.status === "approved");
    if (approved.length === 0) return;
    setIsTransferringBatch(true);
    setWorkbookError(null);
    setTaskProgress({
      active: true,
      label: `Batch filling ${approved.length} approved records`,
      detail: `Opening ${effectiveWorkbook.fileName}...`,
      percent: 4,
      current: 0,
      total: approved.length,
    });
    try {
      let rollingBuffer = await loadWorkbookBuffer(effectiveWorkbook.id);
      if (!rollingBuffer) throw new Error("Stored workbook file is missing. Re-upload it in Workbook tab.");
      let totalCells = 0;
      const newLogs = [];
      for (let i = 0; i < approved.length; i++) {
        const item = approved[i];
        const res = await fillWorkbookSurgically(
          {
            profile: effectiveWorkbook,
            sourceBuffer: rollingBuffer,
            extractedValues: item.extractedValues,
            mode: "auto",
            template: effectiveTemplate,
            customSynonyms,
            enableLabelValueCells: true,
            packetType,
            activeFormSheetNames: activePacketFormSheetNames,
            blockedMappings: brainMemory.blockedMappings,
          },
          (p) => {
            const overall = Math.round(((i + p.percent / 100) / approved.length) * 98);
            setTaskProgress({
              active: true,
              label: `Batch filling ${approved.length} approved records`,
              detail: `${item.fileName} — ${p.detail}`,
              percent: Math.max(4, Math.min(99, overall)),
              current: i + 1,
              total: approved.length,
            });
          }
        );
        rollingBuffer = res.buffer;
        totalCells += res.updatedCells;
        newLogs.push({
          id: `wfl-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          pdfName: item.fileName,
          mode: res.mode,
          sheetName: res.sheetName,
          rowNumber: res.rowNumber,
          updatedCells: res.updatedCells,
          formCellsUpdated: res.formCellsUpdated,
          filledAt: new Date().toISOString(),
        });
      }
      await saveWorkbookBuffer(effectiveWorkbook.id, rollingBuffer, effectiveWorkbook.fileName);
      await downloadExcelBuffer(rollingBuffer, getOutputWorkbookFileName(effectiveWorkbook.fileName));
      const now = new Date().toISOString();
      const ids = new Set(approved.map((a) => a.id));
      setBatchItems((prev) =>
        prev.map((b) => (ids.has(b.id) ? { ...b, status: "transferred", transferredAt: now } : b))
      );
      handleUpdateWorkbookProfile({
        ...effectiveWorkbook,
        lastUpdatedAt: now,
        fillHistory: [...newLogs, ...effectiveWorkbook.fillHistory].slice(0, 40),
      });
      setActivityLog((prev) =>
        appendActivity(
          prev,
          "batch-transferred",
          `Filled ${approved.length} approved records (${totalCells} cells) into "${effectiveWorkbook.fileName}"`,
          effectiveWorkbook.fileName
        )
      );
      setBatchNotice(
        `Filled ${approved.length} approved records into "${effectiveWorkbook.fileName}" — other sheets untouched.`
      );
    } catch (err) {
      setLastError(err instanceof Error ? err.message : "Batch Excel fill failed.");
    } finally {
      window.setTimeout(() => setTaskProgress(null), 160);
      setIsTransferringBatch(false);
    }
  };

  const handleExportBackup = async () => {
    const payload = {
      templates,
      rows,
      rawLogs,
      learnedRules,
      activityLog,
      activeTemplateId,
      customSynonyms,
      aiToolsConfig: aiConfig,
    };
    const checksum = await exportPortableBackup(payload);
    const api = getPortableStateApi();
    let portableNote = "";
    if (api?.isElectron && typeof api.saveBackup === "function") {
      try {
        const now = new Date();
        const stamp = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
        const res = await api.saveBackup({
          fileName: `SheetBridge_Backup_${stamp}.json`,
          jsonText: JSON.stringify(
            {
              app: "SheetBridge",
              version: 3,
              exportedAt: new Date().toISOString(),
              checksum,
              ...payload,
            },
            null,
            2
          ),
        });
        if (res?.saved) portableNote = " + saved in SheetBridge-Data/backups";
      } catch {
        // Download copy already completed
      }
    }
    setActivityLog((prev) =>
      appendActivity(
        prev,
        "backup-exported",
        `Exported verified backup bundle (SHA-256: ${checksum.slice(0, 10)}...)${portableNote}`,
        `${rows.length} rows`
      )
    );
    setBatchNotice(`Exported SHA-256 verified backup (${checksum.slice(0, 10)}...)${portableNote}.`);
  };

  const handleImportBackup = async (file: File) => {
    setLastError(null);
    try {
      const text = await file.text();
      const { backup, integrityNote } = await parseAndVerifyPortableBackup(text);
      setTemplates(backup.templates);
      setRows(backup.rows);
      setRawLogs(backup.rawLogs);
      setLearnedRules(backup.learnedRules);
      if (Array.isArray(backup.customSynonyms)) {
        setCustomSynonyms(backup.customSynonyms);
      }
      if (backup.aiToolsConfig) {
        setAiConfig(backup.aiToolsConfig);
      }
      if (Array.isArray(backup.activityLog) && backup.activityLog.length > 0) {
        setActivityLog(
          appendActivity(
            backup.activityLog,
            "backup-restored",
            `Restored backup (${integrityNote})`,
            file.name
          )
        );
      } else {
        setActivityLog((prev) =>
          appendActivity(prev, "backup-restored", `Restored backup (${integrityNote})`, file.name)
        );
      }
      setActiveTemplateId(backup.activeTemplateId);
      setBatchNotice(
        `Restored ${backup.templates.length} templates, ${backup.rows.length} rows, ${backup.learnedRules.length} rules — ${integrityNote}.`
      );
      setView("sheet");
    } catch (err) {
      setLastError(
        err instanceof Error ? err.message : "Could not restore backup file."
      );
    }
  };

  const handleAuditWorkbook = () => {
    if (!effectiveWorkbook || !currentExtraction) return;
    setWorkbookAuditResult(
      auditWorkbookFillWithMiniBrain({
        profile: effectiveWorkbook,
        extractedValues: currentExtraction.rowValues,
        selectedFieldKeys,
        packetType,
        activeFormSheetNames: activePacketFormSheetNames,
        memory: brainMemory,
      })
    );
  };

  const handleLearnSkipMapping = (colHeader: string, fieldKey: string, reason: string) => {
    const nextMemory = recordBlockedMapping(brainMemory, colHeader, fieldKey, reason);
    setBrainMemory(nextMemory);
    if (effectiveWorkbook) {
      const nextProfile: WorkbookProfile = {
        ...effectiveWorkbook,
        sheets: effectiveWorkbook.sheets.map((s) =>
          s.name !== effectiveWorkbook.masterSheetName
            ? s
            : {
                ...s,
                columns: s.columns.map((c) =>
                  c.header === colHeader && c.mappedFieldKey === fieldKey
                    ? { ...c, mappedFieldKey: "", confidence: 0 }
                    : c
                ),
              }
        ),
      };
      handleUpdateWorkbookProfile(nextProfile);
      if (currentExtraction) {
        setWorkbookAuditResult(
          auditWorkbookFillWithMiniBrain({
            profile: nextProfile,
            extractedValues: currentExtraction.rowValues,
            selectedFieldKeys,
            packetType,
            activeFormSheetNames: activePacketFormSheetNames,
            memory: nextMemory,
          })
        );
      }
    }
    setWorkbookNotice(`Learned rule: "${colHeader}" will never be filled from "${fieldKey}".`);
  };

  // Windows desktop keyboard shortcuts: Ctrl+1..7 switch tabs, Ctrl+S exports Excel,
  // Ctrl+Enter approves active form, Alt+Left/Right steps through batch queue
  const keyHandlerRef = useRef<(e: KeyboardEvent) => void>(() => {});
  keyHandlerRef.current = (e: KeyboardEvent) => {
    const target = e.target as HTMLElement | null;
    const isEditing =
      target &&
      (target.tagName === "INPUT" ||
        target.tagName === "TEXTAREA" ||
        target.tagName === "SELECT" ||
        target.isContentEditable);

    if (e.altKey && !e.ctrlKey && !e.metaKey && view === "extract" && batchPosition) {
      if (e.key === "ArrowLeft") {
        e.preventDefault();
        handleStepBatch(-1);
        return;
      }
      if (e.key === "ArrowRight") {
        e.preventDefault();
        handleStepBatch(1);
        return;
      }
    }

    if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
    if (e.key.toLowerCase() === "k") {
      e.preventDefault();
      setPaletteOpen((prev) => !prev);
      return;
    }
    if (!isEditing && !e.shiftKey && e.key.toLowerCase() === "z" && view === "extract" && lastFieldUndo) {
      e.preventDefault();
      handleUndoLastFieldEdit();
      return;
    }
    if (e.key.toLowerCase() === "s") {
      e.preventDefault();
      handleExportExcel();
      return;
    }
    if (e.key === "Enter" && view === "extract" && currentPdf && currentExtraction) {
      e.preventDefault();
      handleApproveCurrentRecord();
      return;
    }
    if (isEditing) return;
    const idx = Number(e.key) - 1;
    if (idx >= 0 && idx < NAV_ITEMS.length) {
      e.preventDefault();
      setView(NAV_ITEMS[idx].id);
    }
  };

  const commandActions: CommandPaletteAction[] = [
    ...NAV_ITEMS.map((item, idx) => ({
      id: `nav-${item.id}`,
      label: item.label,
      group: `Go to · ${item.group}`,
      description: item.tip,
      shortcut: `Ctrl+${idx + 1}`,
      icon: item.icon,
      onSelect: () => {
        setView(item.id);
        setSidebarOpen(false);
      },
    })),
    {
      id: "act-ai-reread",
      label: "AI Re-Read active PDF",
      group: "Smart Tools",
      description: "Re-scan the loaded PDF using offline Mini Brain context extraction",
      icon: Sparkles,
      disabled: !currentPdf,
      onSelect: () => {
        setView("extract");
        handleAiReadForm();
      },
    },
    {
      id: "act-deep-rescue",
      label: "Deep Rescue missing fields",
      group: "Smart Tools",
      description: "Search across all PDF text blocks to recover blank banking fields",
      icon: Wand2,
      disabled: !currentPdf || !currentExtraction,
      onSelect: () => {
        setView("extract");
        handleDeepRescueFields();
      },
    },
    {
      id: "act-split-addr",
      label: "Split Current Address into Line 1 & Line 2",
      group: "Smart Tools",
      description: "Break single-line PDF Current Address at Tehsil / District boundaries",
      icon: Scissors,
      disabled: !currentExtraction,
      onSelect: () => {
        setView("extract");
        handleSplitAddressFields();
      },
    },
    {
      id: "act-split-branch",
      label: "Split Branch Code & Branch Name",
      group: "Smart Tools",
      description: "Separate combined branch text (e.g. 1894 CHOWK AZAM) into Code and Name",
      icon: Scissors,
      disabled: !currentExtraction,
      onSelect: () => {
        setView("extract");
        handleSplitBranchFields();
      },
    },
    {
      id: "act-normalize",
      label: "Clean & normalize field formatting",
      group: "Smart Tools",
      description: "Standardize CNIC dashes, phone numbers, dates, and casing",
      icon: SlidersHorizontal,
      disabled: !currentExtraction,
      onSelect: () => {
        setView("extract");
        handleNormalizeCurrentFields();
      },
    },
    {
      id: "act-ai-check",
      label: "Run AI Check on active record",
      group: "Review & Output",
      description: "Validate CNIC, IBAN, dates, branch code/name, and address separation",
      icon: ShieldCheck,
      disabled: !currentExtraction,
      onSelect: () => {
        setView("extract");
        handleAiAuditRecord();
      },
    },
    {
      id: "act-approve",
      label: "Approve active record",
      group: "Review & Output",
      description: "Mark the current extracted PDF record as verified and ready for export",
      shortcut: "Ctrl+Enter",
      icon: ListChecks,
      disabled: !currentPdf || !currentExtraction,
      onSelect: () => {
        setView("extract");
        handleApproveCurrentRecord();
      },
    },
    {
      id: "act-ai-map",
      label: "AI Study Workbook columns",
      group: "Excel Workbook",
      description: "Re-match your Excel workbook headers to extracted banking fields",
      icon: Layers,
      disabled: !activeWorkbookId,
      onSelect: () => {
        setView("workbook");
        handleAiMapColumns();
      },
    },
    {
      id: "act-audit-workbook",
      label: "Audit Excel Fill preview",
      group: "Excel Workbook",
      description: "Inspect every planned Excel cell write before saving to .xlsx",
      icon: ShieldCheck,
      disabled: !activeWorkbookId || !currentExtraction,
      onSelect: () => {
        setView("workbook");
        handleAuditWorkbook();
      },
    },
    {
      id: "act-export-excel",
      label: "Export Master Sheet (.xlsx)",
      group: "Review & Output",
      description: "Download all saved Master Sheet rows immediately as an Excel workbook",
      shortcut: "Ctrl+S",
      icon: Download,
      onSelect: handleExportExcel,
    },
    {
      id: "act-toggle-sidebar",
      label: sidebarCollapsed ? "Expand navigation sidebar" : "Collapse sidebar to icon rail",
      group: "View",
      description: "Switch between full labels and compact icons for extra split-screen width",
      icon: sidebarCollapsed ? PanelLeftOpen : PanelLeftClose,
      onSelect: toggleSidebarCollapsed,
    },
  ];

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => keyHandlerRef.current(e);
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, []);

  return (
    <div className="min-h-screen lg:h-screen lg:overflow-hidden flex bg-[#F4F6F8] text-[#0F172A]">
      <TaskProgressOverlay progress={taskProgress} />

      {sidebarOpen && (
        <div
          className="fixed inset-0 z-30 bg-slate-900/30 backdrop-blur-[1px] lg:hidden"
          onClick={() => setSidebarOpen(false)}
        />
      )}

      <aside
        className={`fixed inset-y-0 left-0 z-40 bg-white border-r border-[#DCE4EC] flex flex-col shrink-0 transition-[transform,width] duration-200 lg:static lg:translate-x-0 ${
          sidebarCollapsed ? "w-[244px] lg:w-[68px]" : "w-[244px]"
        } ${
          sidebarOpen ? "translate-x-0 shadow-xl lg:shadow-none" : "-translate-x-full"
        }`}
      >
        <div
          className={`h-[60px] border-b border-[#EBF0F5] flex items-center shrink-0 ${
            sidebarCollapsed ? "px-4 lg:px-0 lg:justify-center" : "px-4 justify-between"
          }`}
        >
          <button
            type="button"
            onClick={() => {
              setView("extract");
              setSidebarOpen(false);
            }}
            title="Return to the Extract PDF home screen to load a new PDF or continue reviewing fields."
            className={`flex items-center gap-2.5 whitespace-nowrap shrink-0 group ${
              sidebarCollapsed ? "lg:justify-center" : ""
            }`}
          >
            <img
              src={`${(typeof import.meta !== "undefined" && import.meta.env?.BASE_URL) || "/"}icon.svg`}
              alt=""
              className="w-7 h-7 rounded-lg shadow-xs ring-1 ring-black/5 shrink-0"
              referrerPolicy="no-referrer"
            />
            <span
              className={`text-[15px] font-bold tracking-tight text-[#0F172A] group-hover:text-[#0C6B41] transition-colors inline-flex items-baseline gap-1.5 ${
                sidebarCollapsed ? "lg:hidden" : ""
              }`}
            >
              <span>SheetBridge</span>
              <span className="text-[10px] font-semibold font-mono text-[#64748B]">v{APP_VERSION}</span>
            </span>
          </button>
          <button
            type="button"
            onClick={toggleSidebarCollapsed}
            title={
              sidebarCollapsed
                ? "Expand the navigation sidebar to show screen names and counts"
                : "Collapse the navigation sidebar to an icon rail for wider PDF and Excel space"
            }
            aria-label={sidebarCollapsed ? "Expand navigation sidebar" : "Collapse navigation sidebar"}
            className={`hidden lg:inline-flex sb-icon-btn !w-7 !h-7 !border-transparent !shadow-none !bg-transparent hover:!bg-[#F1F5F9] ${
              sidebarCollapsed ? "lg:hidden" : ""
            }`}
          >
            <PanelLeftClose className="w-4 h-4 text-[#64748B]" />
          </button>
          <button
            type="button"
            onClick={() => setSidebarOpen(false)}
            title="Close the navigation menu sidebar"
            aria-label="Close navigation"
            className="lg:hidden sb-icon-btn !w-7 !h-7 !border-transparent !shadow-none !bg-transparent hover:!bg-[#F1F5F9]"
          >
            <X className="w-4 h-4 text-[#475569]" />
          </button>
        </div>

        {/* Quick Jump Command Palette trigger */}
        <div className={`px-3 pt-3 pb-1 shrink-0 ${sidebarCollapsed ? "lg:px-2.5" : ""}`}>
          <button
            type="button"
            onClick={() => setPaletteOpen(true)}
            title="Open the Quick Jump menu to search screens and run actions from the keyboard (Ctrl+K)"
            aria-label="Open Quick Jump command palette"
            className={`w-full flex items-center gap-2 h-8.5 rounded-lg border border-[#DCE4EC] bg-[#F8FAFC] hover:bg-white hover:border-[#B9C8D8] text-[#64748B] hover:text-[#0F172A] transition-all cursor-pointer ${
              sidebarCollapsed
                ? "px-2.5 justify-between lg:px-0 lg:justify-center"
                : "px-2.5 justify-between"
            }`}
          >
            <span className="flex items-center gap-2 min-w-0">
              <Search className="w-3.5 h-3.5 shrink-0 text-[#64748B]" aria-hidden="true" />
              <span className={`text-[12px] font-medium truncate ${sidebarCollapsed ? "lg:hidden" : ""}`}>
                Quick Jump…
              </span>
            </span>
            <kbd className={`sb-kbd ${sidebarCollapsed ? "lg:hidden" : ""}`}>Ctrl+K</kbd>
          </button>
        </div>

        <nav className={`flex-1 py-3 overflow-y-auto space-y-4 ${sidebarCollapsed ? "px-3 lg:px-2" : "px-3"}`}>
          {NAV_GROUPS.map((group, groupIdx) => {
            const items = NAV_ITEMS.filter((i) => i.group === group);
            return (
              <div
                key={group}
                className={`space-y-0.5 ${
                  groupIdx > 0 ? "pt-3 border-t border-[#EDF2F7]" : ""
                }`}
              >
                <p
                  className={`px-2.5 pb-1.5 text-[10.5px] font-semibold uppercase tracking-[0.06em] text-[#94A3B8] ${
                    sidebarCollapsed ? "lg:hidden" : ""
                  }`}
                >
                  {group}
                </p>
                {items.map((item) => {
                  const navIdx = NAV_ITEMS.indexOf(item);
                  const Icon = item.icon;
                  const active = view === item.id;
                  const count =
                    item.id === "batch"
                      ? batchItems.length
                      : item.id === "workbook"
                      ? workbookProfiles.length
                      : item.id === "sheet"
                      ? rows.length
                      : item.id === "rules"
                      ? learnedRules.length
                      : 0;
                  return (
                    <button
                      key={item.id}
                      type="button"
                      title={`${item.tip} (Ctrl+${navIdx + 1})`}
                      aria-label={item.label}
                      onClick={() => {
                        setView(item.id);
                        setSidebarOpen(false);
                      }}
                      className={`group relative w-full flex items-center gap-2.5 py-2 text-[13px] rounded-[9px] transition-all whitespace-nowrap cursor-pointer ${
                        sidebarCollapsed
                          ? "px-2.5 justify-between lg:px-0 lg:justify-center"
                          : "px-2.5 justify-between"
                      } ${
                        active
                          ? "bg-gradient-to-b from-[#EFF9F4] to-[#E4F4EC] text-[#0A5A36] font-semibold shadow-[inset_0_0_0_1px_rgba(12,107,65,0.16)]"
                          : "text-[#475569] hover:bg-[#F3F6F9] hover:text-[#0F172A] font-medium"
                      }`}
                    >
                      <span
                        className={`flex items-center gap-2.5 min-w-0 ${
                          sidebarCollapsed ? "lg:justify-center" : ""
                        }`}
                      >
                        <span
                          className={`inline-flex items-center justify-center w-6 h-6 rounded-md shrink-0 transition-colors ${
                            active
                              ? "bg-[#0C6B41] text-white shadow-[0_1px_2px_rgba(12,107,65,0.28)]"
                              : "text-[#64748B] group-hover:text-[#0F172A] group-hover:bg-white"
                          }`}
                        >
                          <Icon className="w-3.5 h-3.5" aria-hidden="true" />
                        </span>
                        <span className={`truncate ${sidebarCollapsed ? "lg:hidden" : ""}`}>
                          {item.label}
                        </span>
                      </span>
                      {count > 0 && (
                        <span
                          className={`text-[10.5px] font-mono tabular-nums px-1.5 py-0.5 rounded-md ${
                            sidebarCollapsed ? "lg:hidden" : ""
                          } ${
                            active
                              ? "bg-white/80 text-[#0A5A36] font-semibold"
                              : "bg-[#F1F5F9] text-[#64748B]"
                          }`}
                        >
                          {count}
                        </span>
                      )}
                    </button>
                  );
                })}
              </div>
            );
          })}
        </nav>

        <div
          className={`border-t border-[#EBF0F5] text-[11px] text-[#64748B] shrink-0 ${
            sidebarCollapsed ? "px-3.5 py-3 lg:px-2 lg:flex lg:justify-center" : "px-3.5 py-3"
          }`}
        >
          {taskProgress?.active ? (
            <div className="space-y-1.5 w-full">
              <div
                className={`flex items-center justify-between gap-2 tabular-nums ${
                  sidebarCollapsed ? "lg:hidden" : ""
                }`}
              >
                <span className="truncate text-[#0F172A] font-medium">{taskProgress.label}</span>
                <span className="font-mono text-[#0C6B41] font-semibold">
                  {Math.round(taskProgress.percent)}%
                </span>
              </div>
              <div className="h-1.5 w-full bg-[#E2E8F0] rounded-full overflow-hidden">
                <div
                  className="h-full w-full bg-[#0C6B41] origin-left transition-transform duration-150"
                  style={{ transform: `scaleX(${Math.max(0, Math.min(1, taskProgress.percent / 100))})` }}
                />
              </div>
            </div>
          ) : sidebarCollapsed ? (
            <button
              type="button"
              onClick={toggleSidebarCollapsed}
              title="Expand the navigation sidebar to show screen names and counts"
              aria-label="Expand navigation sidebar"
              className="hidden lg:inline-flex sb-icon-btn !w-8 !h-8"
            >
              <PanelLeftOpen className="w-4 h-4 text-[#475569]" />
            </button>
          ) : (
            <div className="flex items-center justify-between gap-2">
              <span className="truncate text-[#64748B]">100% offline workspace</span>
              <span className="sb-kbd">Ctrl+S</span>
            </div>
          )}
        </div>
      </aside>

      <div className="flex-1 flex flex-col min-w-0 lg:h-screen lg:overflow-hidden">
        <header className="relative h-[60px] bg-white/95 backdrop-blur-sm border-b border-[#DCE4EC] px-4 lg:px-6 flex items-center justify-between gap-4 shrink-0 sticky top-0 z-20">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setSidebarOpen(true)}
              title="Open the navigation menu to switch screens"
              aria-label="Open navigation"
              className="lg:hidden sb-icon-btn -ml-1"
            >
              <Menu className="w-4 h-4 text-[#334155]" />
            </button>
            <div className="flex items-center gap-2 min-w-0 text-[13px]">
              <span className="hidden sm:inline text-[#64748B] whitespace-nowrap truncate max-w-[260px]">
                {activeTemplate.name}
              </span>
              <span className="hidden sm:inline text-[#CBD5E1]" aria-hidden="true">
                /
              </span>
              <h1 className="text-[15px] font-semibold text-[#0F172A] truncate">
                {VIEW_TITLES[view]}
              </h1>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <PWAInstallButton />
            <button
              type="button"
              onClick={() => setPaletteOpen(true)}
              title="Open Quick Jump to search screens, tools, and shortcuts (Ctrl+K)"
              aria-label="Quick Jump menu"
              className="sb-btn-secondary sb-btn-compact sm:px-2.5"
            >
              <Search className="w-3.5 h-3.5 text-[#64748B]" aria-hidden="true" />
              <span className="hidden md:inline text-[#475569]">Jump</span>
              <kbd className="hidden lg:inline-flex sb-kbd ml-0.5">Ctrl+K</kbd>
            </button>
            <span className="sb-divider hidden sm:inline-block" aria-hidden="true" />
            <button
              type="button"
              onClick={() => setView("help")}
              title="Open the complete step-by-step User Manual, every-button guide, shortcuts, and troubleshooting FAQ (Ctrl+8)"
              aria-label="Open User Manual and Help"
              className={
                view === "help"
                  ? "sb-btn-soft sb-btn-compact"
                  : "sb-btn-secondary sb-btn-compact"
              }
            >
              <HelpCircle className="w-3.5 h-3.5" aria-hidden="true" />
              <span className="hidden sm:inline">Help</span>
            </button>
            <button
              type="button"
              onClick={handleExportExcel}
              title="Download all saved Master Sheet customer rows as an Excel .xlsx file immediately (Ctrl+S)"
              className="sb-btn-primary"
            >
              <Download className="w-3.5 h-3.5" aria-hidden="true" />
              <span>Export Excel</span>
            </button>
          </div>

          {/* Crisp top hairline determinate progress bar during active tasks */}
          {taskProgress?.active && (
            <div className="absolute inset-x-0 bottom-0 h-[2px] bg-[#E2E8F0] overflow-hidden">
              <div
                className="h-full w-full bg-[#0C6B41] origin-left transition-transform duration-150"
                style={{ transform: `scaleX(${Math.max(0, Math.min(1, taskProgress.percent / 100))})` }}
              />
            </div>
          )}
        </header>

        <main className="flex-1 lg:overflow-y-auto p-2.5 lg:p-3.5">
          <div key={view} className="w-full animate-view-in space-y-3">
          {(view === "extract" || view === "workbook" || view === "forms" || view === "sheet") && (
            <div className="sb-surface px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-1.5 min-w-0">
                {(
                  [
                    {
                      num: 1,
                      label: "Choose Files",
                      sub: effectiveWorkbook ? effectiveWorkbook.fileName : "Pick PDF & .xlsx",
                      done: Boolean(effectiveWorkbook && currentPdf),
                      active: view === "extract" && (!effectiveWorkbook || !currentPdf),
                      target: "extract" as AppView,
                      tip: "Step 1: Select your Excel workbook (.xlsx with Data sheet) once and choose a customer PDF.",
                    },
                    {
                      num: 2,
                      label: "Extract & Match",
                      sub: currentExtraction ? `${selectedFieldKeys.size} labels ready` : "Side-by-side labels",
                      done: Boolean(currentExtraction && selectedFieldKeys.size > 0),
                      active: view === "extract" && Boolean(effectiveWorkbook && currentPdf) && !isCurrentApproved,
                      target: "extract" as AppView,
                      tip: "Step 2: Review PDF values side-by-side against your Excel Data sheet labels and use AI split tools.",
                    },
                    {
                      num: 3,
                      label: "Confirm & Fill",
                      sub: effectiveWorkbook?.fillHistory?.[0]
                        ? `Row ${effectiveWorkbook.fillHistory[0].rowNumber} filled`
                        : "Save to Data sheet",
                      done: Boolean(effectiveWorkbook?.fillHistory?.length),
                      active: (view === "extract" && isCurrentApproved) || view === "workbook",
                      target: "extract" as AppView,
                      tip: "Step 3: Approve checked fields and click Fill Data Sheet (keeps unchecked Excel cells intact, no auto-export).",
                    },
                    {
                      num: 4,
                      label: "Preview & Print",
                      sub: "Forms · PDF · .xlsx",
                      done: false,
                      active: view === "forms",
                      target: "forms" as AppView,
                      tip: "Step 4: Choose account forms, verify layout fidelity, print direct, export PDF, or export filled .xlsx.",
                    },
                  ] as const
                ).map((step, idx) => (
                  <div key={step.num} className="flex items-center gap-1.5 min-w-0">
                    {idx > 0 && (
                      <ArrowRight className="w-3.5 h-3.5 text-[#CBD5E1] shrink-0 hidden sm:inline" aria-hidden="true" />
                    )}
                    <button
                      type="button"
                      onClick={() => setView(step.target)}
                      title={step.tip}
                      className={`inline-flex items-center gap-2 px-2.5 py-1.5 rounded-lg text-left transition-colors border ${
                        step.active
                          ? "bg-[#EDF7F2] border-[#9AD2B5] text-[#095634]"
                          : step.done
                          ? "bg-[#F8FAFC] border-[#DCE4EC] text-[#0F172A] hover:bg-[#F1F5F9]"
                          : "bg-white border-transparent text-[#64748B] hover:bg-[#F8FAFC] hover:border-[#E2E8F0]"
                      }`}
                    >
                      <span
                        className={`w-5 h-5 rounded-full text-[11px] font-bold flex items-center justify-center shrink-0 tabular-nums ${
                          step.done && !step.active
                            ? "bg-[#0C6B41] text-white"
                            : step.active
                            ? "bg-[#0C6B41] text-white"
                            : "bg-[#E2E8F0] text-[#475569]"
                        }`}
                      >
                        {step.done && !step.active ? (
                          <CheckCircle2 className="w-3.5 h-3.5" aria-hidden="true" />
                        ) : (
                          step.num
                        )}
                      </span>
                      <span className="min-w-0 leading-tight">
                        <span className="block text-[11.5px] font-semibold whitespace-nowrap">
                          {step.label}
                        </span>
                        <span className="block text-[10px] text-[#64748B] truncate max-w-[140px]">
                          {step.sub}
                        </span>
                      </span>
                    </button>
                  </div>
                ))}
              </div>
              {effectiveWorkbook && (
                <button
                  type="button"
                  onClick={handleExportWorkingWorkbook}
                  disabled={isFillingWorkbook}
                  title={`Download a filled .xlsx copy of "${effectiveWorkbook.fileName}" cleanly without modifying your original template on disk.`}
                  className="sb-btn-secondary sb-btn-compact shrink-0"
                >
                  <Download className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                  <span>Export Filled .xlsx</span>
                </button>
              )}
            </div>
          )}

          <Suspense
            fallback={
              <div className="bg-white border border-[#E2E8F0] rounded-lg px-6 py-12 text-center text-xs text-[#64748B]">
                Loading {VIEW_TITLES[view]}...
              </div>
            }
          >
          {view === "extract" && (
            <ExtractView
              templates={templates}
              activeTemplate={effectiveTemplate}
              onSelectTemplate={handleSelectTemplate}
              autoDetectTemplate={autoDetectTemplate}
              onToggleAutoDetect={setAutoDetectTemplate}
              autoAppendRows={autoAppendRows}
              onToggleAutoAppend={(val) => {
                setAutoAppendRows(val);
                saveAutoAppend(val);
              }}
              currentPdf={currentPdf}
              currentExtraction={currentExtraction}
              isProcessing={isProcessing}
              batchNotice={batchNotice}
              lastError={lastError}
              onDismissError={() => setLastError(null)}
              onDismissNotice={() => setBatchNotice(null)}
              rowCount={activeTemplateRows.length}
              allRows={rows}
              learnedCount={activeLearnedCount}
              onFilesSelected={processPdfFiles}
              onUpdateFieldValue={handleUpdateFieldValue}
              onTeachField={handleTeachField}
              onTeachExcelRowMapping={handleTeachExcelRowMapping}
              onCommitCurrentRow={handleCommitCurrentRow}
              onUpdateExistingRow={handleUpdateExistingRow}
              onOpenSheet={() => setView("sheet")}
              selectedFieldKeys={selectedFieldKeys}
              onChangeSelectedFieldKeys={setSelectedFieldKeys}
              lockedExcelCellRefs={lockedExcelCellRefs}
              onChangeLockedExcelCellRefs={setLockedExcelCellRefs}
              excludedPdfCellRefs={excludedPdfCellRefs}
              onChangeExcludedPdfCellRefs={setExcludedPdfCellRefs}
              onAiFixLabelsFromForms={handleAiFixLabelsFromForms}
              onRemapExcelColumn={handleRemapExcelColumn}
              activeWorkbookName={effectiveWorkbook?.fileName || null}
              workbookProfiles={workbookProfiles}
              activeWorkbook={effectiveWorkbook}
              onSelectWorkbook={(id) => {
                setLockedExcelCellRefs(new Set());
                setExcludedPdfCellRefs(new Set());
                setActiveWorkbookId(id);
              }}
              onUploadWorkbook={handleUploadWorkbook}
              excelCurrentValues={excelCurrentValues}
              excelOrderedFields={excelOrderedFields}
              onFillActiveWorkbook={(overrideKeys) =>
                handleFillWorkbook({
                  mode: "auto",
                  keepUpdatingWorkbook: true,
                  downloadWorkbook: false,
                  navigateToPreview: true,
                  overrideSelectedFieldKeys: overrideKeys,
                })
              }
              onOpenWorkbook={() => setView("workbook")}
              onSplitAddressFields={handleSplitAddressFields}
              onSplitBranchFields={handleSplitBranchFields}
              isFillingWorkbook={isFillingWorkbook}
              applicantRole={applicantRole}
              onChangeApplicantRole={(role) => {
                setApplicantRole(role);
                if (currentBatchItemId) {
                  setBatchItems((prev) =>
                    prev.map((b) => (b.id === currentBatchItemId ? { ...b, applicantRole: role } : b))
                  );
                }
              }}
              isCurrentApproved={isCurrentApproved}
              onApproveCurrent={handleApproveCurrentRecord}
              isAiReading={isAiReading}
              isAiAuditing={isAiAuditing}
              aiAuditResult={aiAuditResult}
              onAiReadForm={handleAiReadForm}
              onDeepRescueFields={handleDeepRescueFields}
              onAiAuditRecord={handleAiAuditRecord}
              onApplyAiSuggestion={handleApplyAiSuggestion}
              onApplyAllAiSuggestions={handleApplyAllAiSuggestions}
              onApplyFieldSuggestion={handleApplyFieldSuggestion}
              onDismissFieldSuggestion={handleDismissFieldSuggestion}
              onNormalizeFields={handleNormalizeCurrentFields}
              onDismissAiAudit={() => setAiAuditResult(null)}
              aiConfig={aiConfig}
              onChangeAiConfig={setAiConfig}
              customSynonyms={customSynonyms}
              onAddCustomSynonym={handleAddCustomSynonym}
              onDeleteCustomSynonym={handleDeleteCustomSynonym}
              onUndoLastLearn={handleUndoLastLearn}
              canUndoLearn={Boolean(lastLearnedUndo)}
              onUndoLastFieldEdit={handleUndoLastFieldEdit}
              canUndoFieldEdit={Boolean(lastFieldUndo)}
              excelSyncedColCount={excelSyncedColCount}
              excelMappedKeys={getActiveExcelMappedKeys(effectiveWorkbook, activePacketFormSheetNames)}
              autoSelectExcelOnly={autoSelectExcelOnly}
              onToggleAutoSelectExcelOnly={setAutoSelectExcelOnly}
              boxLayoutProfiles={boxLayoutProfiles}
              onSaveBoxLayoutRect={handleSaveBoxLayoutRect}
              onDeleteBoxLayoutProfile={handleDeleteBoxLayoutProfile}
              batchPosition={batchPosition}
              onStepBatch={handleStepBatch}
              jointPacketMode={jointPacketMode}
              onChangeJointPacketMode={setJointPacketMode}
              packetType={packetType}
              onChangePacketType={setPacketType}
              accountCategory={accountCategory}
              onChangeAccountCategory={setAccountCategory}
              packetFlags={packetFlags}
              onChangePacketFlags={setPacketFlags}
            />
          )}

          {view === "batch" && (
            <BatchHistoryView
              batchItems={batchItems}
              activityLog={activityLog}
              existingMasterRows={rows}
              activeWorkbookName={effectiveWorkbook?.fileName || null}
              isTransferringBatch={isTransferringBatch}
              onReviewBatchItem={handleReviewBatchItem}
              onReprintBatchItem={handleReprintBatchItem}
              onApproveBatchItem={handleApproveBatchItem}
              onApproveAllClean={handleApproveAllClean}
              onUpdateBatchItemRole={handleUpdateBatchItemRole}
              onRemoveBatchItem={handleRemoveBatchItem}
              onClearBatch={handleClearBatch}
              onTransferApprovedToSheet={handleTransferApprovedToSheet}
              onTransferApprovedToWorkbook={handleTransferApprovedToWorkbook}
              onClearActivityLog={() => setActivityLog([])}
            />
          )}

          {view === "workbook" && (
            <WorkbookView
              profiles={workbookProfiles}
              activeProfile={effectiveWorkbook}
              template={effectiveTemplate}
              currentExtraction={currentExtraction}
              selectedFieldKeys={selectedFieldKeys}
              isStudying={isStudyingWorkbook}
              isFilling={isFillingWorkbook}
              lastError={workbookError}
              lastNotice={workbookNotice}
              onSelectProfile={(id) => setActiveWorkbookId(id)}
              onUploadWorkbook={handleUploadWorkbook}
              onDeleteProfile={handleDeleteWorkbook}
              onUpdateProfile={handleUpdateWorkbookProfile}
              onChangeMasterSheet={handleChangeMasterSheet}
              onRestudyWorkbook={handleRestudyWorkbook}
              onFillAndDownload={handleFillWorkbook}
              onGoToExtract={() => setView("extract")}
              onGoToForms={() => setView("forms")}
              isAiMapping={isAiMapping}
              onAiMapColumns={handleAiMapColumns}
              canNativeExcelExport={hasNativeExcel}
              workbookAuditResult={workbookAuditResult}
              onAuditWorkbook={handleAuditWorkbook}
              onDismissAudit={() => setWorkbookAuditResult(null)}
              onLearnSkipMapping={handleLearnSkipMapping}
              onClearExtractedField={(fieldKey) => {
                handleUpdateFieldValue(fieldKey, "");
                setWorkbookNotice(`Cleared mistaken value in "${fieldKey}".`);
              }}
              blockedMappingsCount={brainMemory.blockedMappings.length}
              onClearAllData={handleClearAllWorkspaceData}
            />
          )}

          {view === "forms" && (
            <FormsPdfView
              profiles={workbookProfiles}
              activeProfile={effectiveWorkbook}
              currentExtraction={currentExtraction}
              currentPdfName={currentPdf?.fileName || null}
              currentRole={applicantRole}
              batchItems={batchItems}
              masterRows={rows}
              activeTemplateId={activeTemplate.id}
              activeTemplate={effectiveTemplate}
              packetOverrides={packetOverrides}
              onChangePacketOverrides={setPacketOverrides}
              focusRecordRequest={focusRecordRequest}
              onUpdateRecordField={handleUpdateFormRecordField}
              customSynonyms={customSynonyms}
              blockedMappings={brainMemory.blockedMappings}
              onSelectProfile={(id) => setActiveWorkbookId(id)}
              onUploadWorkbook={handleUploadWorkbook}
              onDeleteProfile={handleDeleteWorkbook}
              onUpdateProfile={handleUpdateWorkbookProfile}
              onRecordExportActivity={(summary, target) =>
                setActivityLog((prev) => appendActivity(prev, "forms-pdf-exported", summary, target))
              }
              jointPacketMode={jointPacketMode}
              onChangeJointPacketMode={setJointPacketMode}
              packetType={packetType}
              onChangePacketType={setPacketType}
              accountCategory={accountCategory}
              onChangeAccountCategory={setAccountCategory}
              packetFlags={packetFlags}
              onChangePacketFlags={setPacketFlags}
              onDeleteBatchItem={handleRemoveBatchItem}
              onDeleteMasterRow={handleDeleteRow}
              onClearCurrentPdf={handleClearCurrentPdf}
              onClearAllApplicants={handleClearAllApplicants}
              selectedFieldKeys={selectedFieldKeys}
              lockedExcelCellRefs={lockedExcelCellRefs}
              excludedPdfCellRefs={excludedPdfCellRefs}
              activeFormSheetNames={activePacketFormSheetNames}
            />
          )}

          {view === "sheet" && (
            <MasterSheetView
              templates={templates}
              activeTemplate={effectiveTemplate}
              onSelectTemplate={handleSelectTemplate}
              rows={rows}
              rawLogs={rawLogs}
              onUpdateCell={handleUpdateCell}
              onAddBlankRow={handleAddBlankRow}
              onDuplicateRow={handleDuplicateRow}
              onDeleteRow={handleDeleteRow}
              onClearSheet={handleClearSheet}
              onExportExcel={handleExportExcel}
              onImportExcel={handleImportExcel}
              onGoToExtract={() => setView("extract")}
              excelMappedKeys={activeExcelMappedKeys}
              hasActiveWorkbook={Boolean(effectiveWorkbook)}
            />
          )}

          {view === "rules" && (
            <FieldRulesView
              templates={templates}
              activeTemplate={activeTemplate}
              onSelectTemplate={handleSelectTemplate}
              onUpdateTemplate={handleUpdateTemplate}
              onCreateTemplate={handleCreateTemplate}
              onDeleteTemplate={handleDeleteTemplate}
              onResetDefaults={handleResetDefaults}
              currentPdf={currentPdf}
              learnedRules={learnedRules}
              onDeleteLearnedRule={handleDeleteLearnedRule}
              onClearLearnedRules={handleClearLearnedRules}
              customSynonyms={customSynonyms}
              aiConfig={aiConfig}
              excelSyncedColCount={excelSyncedColCount}
              blockedMappings={brainMemory.blockedMappings}
              onDeleteBlockedMapping={(id) =>
                setBrainMemory((prev) => removeBlockedMapping(prev, id))
              }
            />
          )}

          {view === "portable" && (
            <PortableWindowsView
              templateCount={templates.length}
              rowCount={rows.length}
              rawLogCount={rawLogs.length}
              onExportBackup={handleExportBackup}
              onImportBackup={handleImportBackup}
            />
          )}

          {view === "help" && (
            <HelpManualView onNavigate={(next) => setView(next)} />
          )}
          </Suspense>
          </div>
        </main>
      </div>
      <CommandPalette
        open={paletteOpen}
        onClose={() => setPaletteOpen(false)}
        actions={commandActions}
      />
      <HoverTooltip />
      {/* Floating bottom-right toast so confirmations & errors stay visible while scrolled */}
      {(lastError || workbookError || batchNotice || workbookNotice) && (
        <div
          role={lastError || workbookError ? "alert" : "status"}
          aria-live="polite"
          className={`fixed bottom-4 right-4 z-50 max-w-md flex items-start gap-2.5 px-3.5 py-2.5 rounded-lg border shadow-lg text-xs animate-fade-in ${
            lastError || workbookError
              ? "bg-[#FEF2F2] border-[#FECACA] text-[#991B1B]"
              : "bg-[#F0FDF4] border-[#BBF7D0] text-[#14532D]"
          }`}
        >
          {lastError || workbookError ? (
            <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-[#DC2626]" aria-hidden="true" />
          ) : (
            <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5 text-[#0C6B41]" aria-hidden="true" />
          )}
          <span className="leading-snug break-words flex-1 min-w-0">
            {lastError || workbookError || batchNotice || workbookNotice}
          </span>
          {!lastError && !workbookError && lastFieldUndo && batchNotice && (
            <button
              type="button"
              onClick={handleUndoLastFieldEdit}
              className="inline-flex items-center gap-1 font-semibold text-[#0C6B41] hover:underline whitespace-nowrap shrink-0"
            >
              <Undo2 className="w-3 h-3" aria-hidden="true" />
              Undo
            </button>
          )}
          <button
            type="button"
            onClick={() => {
              if (lastError) setLastError(null);
              else if (workbookError) setWorkbookError(null);
              else if (batchNotice) setBatchNotice(null);
              else if (workbookNotice) setWorkbookNotice(null);
            }}
            aria-label="Dismiss notification"
            className="p-0.5 opacity-70 hover:opacity-100 rounded shrink-0"
          >
            <X className="w-3.5 h-3.5" aria-hidden="true" />
          </button>
        </div>
      )}
    </div>
  );
}
