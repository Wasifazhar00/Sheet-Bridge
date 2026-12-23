import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  Check,
  ChevronDown,
  ChevronUp,
  Download,
  FileSpreadsheet,
  FileText,
  Lock,
  Printer,
  Upload,
  Users,
  ZoomIn,
  ZoomOut,
} from "lucide-react";
import type {
  ApplicantRole,
  BatchQueueItem,
  ExtractionResult,
  FormPrintConfig,
  MasterRow,
  WorkbookProfile,
  WorkbookSheetVisuals,
} from "../types";
import {
  borderEdgeToCss,
  buildPrintableDocumentHtml,
  computeImageOffsetRect,
  exportSelectedPagesAsXlsx,
  getSuggestedPdfFilename,
  parsePageRange,
  printHtmlViaHiddenFrame,
  renderWorkbookFormsPreview,
  type PrintableApplicantRecord,
} from "../utils/formPdfRenderer";
import { loadWorkbookBuffer } from "../utils/workbookStorage";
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
  onSelectProfile: (id: string) => void;
  onUploadWorkbook: (file: File) => void;
  onLoadSampleWorkbook: () => void;
  onRecordExportActivity: (summary: string, target: string) => void;
}

interface ElectronDesktopApi {
  isElectron?: boolean;
  exportPdf?: (payload: {
    html: string;
    fileName: string;
    paperSize: "A4" | "Letter" | "Legal";
    landscape: boolean;
    margins: "narrow" | "normal" | "wide";
    preferCSSPageSize?: boolean;
  }) => Promise<{ saved: boolean; filePath?: string; canceled?: boolean; error?: string }>;
}

const DEFAULT_CONFIG: FormPrintConfig = {
  paperSize: "A4",
  orientation: "portrait",
  margins: "normal",
  fitToWidth: true,
  showGridlines: true,
  showHeaderFooter: false,
  headerTitle: "",
  autoFillFormSlots: true,
  includeEmptyRows: false,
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
  onSelectProfile,
  onUploadWorkbook,
  onLoadSampleWorkbook,
  onRecordExportActivity,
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
  const [excludedPageIds, setExcludedPageIds] = useState<Set<string>>(new Set());
  const [excludedFieldsBySheet, setExcludedFieldsBySheet] = useState<Record<string, Set<string>>>({});
  const [expandedFieldSheet, setExpandedFieldSheet] = useState<string | null>(null);
  const [zoom, setZoom] = useState<number>(100);
  const [isDraggingXlsx, setIsDraggingXlsx] = useState(false);
  const [config, setConfig] = useState<FormPrintConfig>(DEFAULT_CONFIG);

  const desktopApi: ElectronDesktopApi | undefined =
    typeof window !== "undefined"
      ? (window as unknown as { sheetBridgeDesktop?: ElectronDesktopApi }).sheetBridgeDesktop
      : undefined;

  // Build available applicant records / files list (Current PDF, Batch Queue, Master Sheet rows)
  const availableRecords = useMemo<PrintableApplicantRecord[]>(() => {
    const list: PrintableApplicantRecord[] = [];
    if (currentExtraction && currentPdfName) {
      list.push({
        id: "current-pdf",
        label:
          currentExtraction.rowValues.title_of_account ||
          currentExtraction.rowValues.name_as_per_cnic ||
          currentPdfName,
        sourceFile: currentPdfName,
        role: currentRole,
        values: currentExtraction.rowValues,
      });
    }
    for (const item of batchItems) {
      if (item.fileName === currentPdfName && item.applicantRole === currentRole && currentExtraction) {
        continue;
      }
      list.push({
        id: `batch-${item.id}`,
        label:
          item.extractedValues.title_of_account ||
          item.extractedValues.name_as_per_cnic ||
          item.fileName,
        sourceFile: item.fileName,
        role: item.applicantRole,
        values: item.extractedValues,
      });
    }
    for (const row of masterRows.filter((r) => r.templateId === activeTemplateId).slice(0, 40)) {
      list.push({
        id: `row-${row.id}`,
        label:
          row.values.title_of_account ||
          row.values.name_as_per_cnic ||
          row.sourceFile,
        sourceFile: row.sourceFile,
        role: row.applicantRole || "Primary Applicant",
        values: row.values,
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

    // Default to Form sheets if any exist, otherwise all sheets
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

  const activeRecords = useMemo(
    () => availableRecords.filter((r) => selectedRecordIds.has(r.id)),
    [availableRecords, selectedRecordIds]
  );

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
        records: activeRecords,
        combineJointRecords,
        config,
        visualsBySheet,
      });
    } catch {
      return [];
    }
  }, [activeProfile, workbookBuffer, selectedSheets, activeRecords, combineJointRecords, config, visualsBySheet]);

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

  // Live filtered preview pages respecting one-click per-form, per-field Keep/Skip toggles
  const allPages = useMemo(() => {
    const hasAnyExcluded = Object.values(excludedFieldsBySheet).some((s) => s.size > 0);
    if (!hasAnyExcluded) return rawPreviewPages;
    if (!activeProfile || !workbookBuffer || selectedSheets.size === 0) return [];
    const orderedNames = activeProfile.sheets
      .map((s) => s.name)
      .filter((name) => selectedSheets.has(name));
    try {
      return renderWorkbookFormsPreview({
        profile: activeProfile,
        sourceBuffer: workbookBuffer,
        selectedSheetNames: orderedNames,
        records: activeRecords,
        combineJointRecords,
        config,
        excludedFieldsBySheet,
        visualsBySheet,
      });
    } catch {
      return rawPreviewPages;
    }
  }, [rawPreviewPages, excludedFieldsBySheet, activeProfile, workbookBuffer, selectedSheets, activeRecords, combineJointRecords, config, visualsBySheet]);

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
    setStatusNotice(null);
    try {
      const html = buildPrintableDocumentHtml(pagesToExport, config, activeProfile.fileName);
      await printHtmlViaHiddenFrame(html);
      onRecordExportActivity(
        `Opened print preview for ${pagesToExport.length} form ${pagesToExport.length === 1 ? "page" : "pages"}`,
        activeProfile.fileName
      );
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
        const res = await desktopApi.exportPdf({
          html,
          fileName: suggestedName,
          paperSize: config.paperSize,
          landscape: config.orientation === "landscape",
          margins: config.margins,
          preferCSSPageSize: config.useExcelPrintSetup !== false,
        });
        if (res.canceled) return;
        if (!res.saved) {
          throw new Error(res.error || "Could not export PDF file.");
        }
        setStatusNotice(`Saved vector PDF (${pagesToExport.length} pages): ${res.filePath || suggestedName}`);
        onRecordExportActivity(
          `Exported ${pagesToExport.length}-page vector PDF from "${activeProfile.fileName}"`,
          suggestedName
        );
        return;
      }

      // Web browser / preview fallback: hidden iframe native Save-as-PDF dialog (no popup blocked)
      await printHtmlViaHiddenFrame(html);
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

  const handleExportSelectedXlsx = () => {
    if (!activeProfile || pagesToExport.length === 0) return;
    const base = activeProfile.fileName.replace(/\.xlsx$/i, "");
    const outName = `${base}_Selected_Forms_${new Date().toISOString().slice(0, 10)}.xlsx`;
    exportSelectedPagesAsXlsx(pagesToExport, outName);
    setStatusNotice(`Exported ${pagesToExport.length} selected form ${pagesToExport.length === 1 ? "sheet" : "sheets"} to "${outName}".`);
    onRecordExportActivity(`Exported ${pagesToExport.length} selected sheets to Excel`, outName);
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
          )}
          <button
            type="button"
            onClick={handleExportSelectedXlsx}
            disabled={pagesToExport.length === 0}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] disabled:opacity-45 whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
            Export .xlsx
          </button>
          <button
            type="button"
            onClick={handlePrintSelected}
            disabled={pagesToExport.length === 0 || isExporting}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#0F172A] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] disabled:opacity-45 whitespace-nowrap"
          >
            <Printer className="w-3.5 h-3.5" aria-hidden="true" />
            Print ({pagesToExport.length})
          </button>
          <button
            type="button"
            onClick={handleExportPdf}
            disabled={pagesToExport.length === 0 || isExporting}
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] disabled:opacity-45 whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" aria-hidden="true" />
            {isExporting ? "Preparing..." : `Export PDF (${pagesToExport.length})`}
          </button>
        </div>
      </div>

      {loadError && (
        <div className="px-4 py-2.5 text-xs text-[#991B1B] bg-[#FEF2F2] border border-[#FECACA] rounded-md">
          {loadError}
        </div>
      )}

      {statusNotice && (
        <div className="px-4 py-2.5 text-xs text-[#14532D] bg-[#F0FDF4] border border-[#BBF7D0] rounded-md flex items-center gap-2">
          <Check className="w-4 h-4 shrink-0" aria-hidden="true" />
          <span>{statusNotice}</span>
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
            <button
              type="button"
              onClick={onLoadSampleWorkbook}
              className="px-4 py-2 text-xs font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC]"
            >
              Load sample workbook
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
                    onClick={() =>
                      setSelectedSheets(
                        new Set(activeProfile.sheets.filter((s) => s.role === "form").map((s) => s.name))
                      )
                    }
                    className="text-[#106C43] font-medium hover:underline"
                  >
                    Forms
                  </button>
                  <button
                    type="button"
                    onClick={() =>
                      setSelectedSheets(new Set(activeProfile.sheets.map((s) => s.name)))
                    }
                    className="text-[#334155] hover:underline"
                  >
                    All
                  </button>
                  <button
                    type="button"
                    onClick={() => setSelectedSheets(new Set())}
                    className="text-[#64748B] hover:underline"
                  >
                    None
                  </button>
                </div>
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
                        <div className="flex items-center gap-2 shrink-0">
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
                      return (
                        <label
                          key={rec.id}
                          className="px-4 py-2 flex items-start gap-2.5 text-xs cursor-pointer hover:bg-[#FAFBFD]"
                        >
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
                      );
                    })}
                  </div>
                  {activeRecords.length > 1 && (
                    <div className="px-4 py-2.5 border-t border-[#ECEFF4] bg-[#FAFBFD]">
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

              <label className="block space-y-1 text-xs">
                <span className="text-[11px] text-[#64748B] block">
                  Page range (blank = all, e.g. 1, 3-4)
                </span>
                <input
                  type="text"
                  value={config.pageRange}
                  onChange={(e) => setConfig({ ...config, pageRange: e.target.value })}
                  placeholder="All pages"
                  className="w-full px-2.5 py-1.5 font-mono text-xs bg-[#F8FAFC] border border-[#D4DAE3] rounded focus:outline-none focus:ring-2 focus:ring-[#106C43]/30"
                />
              </label>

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
            <div className="bg-white border border-[#E2E6EC] rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-2">
              <div className="text-xs text-[#475569] tabular-nums">
                <strong className="text-[#0F172A]">Live preview:</strong>{" "}
                {pagesToExport.length} of {allPages.length} {allPages.length === 1 ? "page" : "pages"} selected · {config.paperSize} {config.orientation}
              </div>
              <div className="flex items-center gap-1.5 text-xs">
                <button
                  type="button"
                  onClick={() => setZoom((z) => Math.max(75, z - 25))}
                  disabled={zoom <= 75}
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
            </div>

            {allPages.length === 0 ? (
              <div className="bg-white border border-[#E2E6EC] rounded-lg px-6 py-16 text-center">
                <FileText className="w-8 h-8 mx-auto text-[#94A3B8]" aria-hidden="true" />
                <p className="mt-3 text-sm font-medium text-[#0F172A]">
                  Select at least one Excel sheet to preview
                </p>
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

                      {/* Simulated Paper Sheet */}
                      <div className="p-4 sm:p-6 bg-[#F1F5F9]/70 overflow-x-auto">
                        {(() => {
                          const ps = config.useExcelPrintSetup !== false ? page.printSetup : undefined;
                          const effectiveOrientation = ps?.orientation || config.orientation;
                          const padCss = ps?.marginsIn
                            ? `${Math.max(8, Math.round(ps.marginsIn.top * 42))}px ${Math.max(8, Math.round(ps.marginsIn.right * 42))}px ${Math.max(8, Math.round(ps.marginsIn.bottom * 42))}px ${Math.max(8, Math.round(ps.marginsIn.left * 42))}px`
                            : config.margins === "narrow"
                            ? "16px"
                            : config.margins === "wide"
                            ? "36px"
                            : "24px";
                          return (
                        <div
                          className="mx-auto bg-white shadow-sm border border-[#CBD5E1] transition-all"
                          style={{
                            width: effectiveOrientation === "landscape" ? `${Math.round(860 * (zoom / 100))}px` : `${Math.round(640 * (zoom / 100))}px`,
                            maxWidth: zoom <= 100 ? "100%" : undefined,
                            padding: padCss,
                          }}
                        >
                          {config.showHeaderFooter && (
                            <div className="flex items-baseline justify-between gap-2 border-b-2 border-[#106C43] pb-1.5 mb-3">
                              <span className="text-xs font-bold text-[#0F172A]">
                                {config.headerTitle || page.sheetName.replace(/_/g, " ")}
                              </span>
                              <span className="text-[10px] text-[#64748B]">
                                {page.applicantRole} · {page.recordLabel}
                              </span>
                            </div>
                          )}

                          <div className="relative w-full">
                            {(page.images || []).map((img) => {
                              const rect = computeImageOffsetRect(img, page);
                              return (
                                <img
                                  key={img.id}
                                  src={img.dataUrl}
                                  alt=""
                                  className="pointer-events-none object-contain absolute z-[2]"
                                  style={{
                                    left: `${rect.leftPct.toFixed(2)}%`,
                                    top: `${rect.topPx}px`,
                                    width: `${rect.widthPx}px`,
                                    height: `${rect.heightPx}px`,
                                  }}
                                />
                              );
                            })}

                            <table
                              className={`w-full border-collapse text-[10px] leading-snug ${
                                config.fitToWidth ? "table-fixed" : "table-auto"
                              }`}
                            >
                              <colgroup>
                                {(() => {
                                  const totalW = Math.max(
                                    1,
                                    page.colWidths.reduce((a, b) => a + b, 0)
                                  );
                                  return page.colWidths.map((w, idx) => (
                                    <col
                                      key={`${page.id}-col-${idx}`}
                                      style={{
                                        width: config.fitToWidth
                                          ? `${((w / totalW) * 100).toFixed(2)}%`
                                          : `${w}px`,
                                      }}
                                    />
                                  ));
                                })()}
                              </colgroup>
                              <tbody>
                                {page.rows.map((row, rIdx) => {
                                  const excelRowIdx = row[0]?.row;
                                  const rowPt =
                                    typeof excelRowIdx === "number"
                                      ? page.rowHeightsPt?.[excelRowIdx]
                                      : undefined;
                                  return (
                                    <tr
                                      key={`${page.id}-r-${rIdx}`}
                                      style={rowPt ? { height: `${rowPt}pt` } : undefined}
                                    >
                                      {row.map((cell, cIdx) => {
                                        const st = cell.style;
                                        const effectiveGrid =
                                          typeof ps?.showGridlines === "boolean"
                                            ? ps.showGridlines
                                            : config.showGridlines;
                                        const fallbackBorder = effectiveGrid
                                          ? "1px solid #cbd5e1"
                                          : "1px solid transparent";
                                        const hasCustomBorders = Boolean(
                                          st?.borderTop ||
                                            st?.borderRight ||
                                            st?.borderBottom ||
                                            st?.borderLeft
                                        );

                                        return (
                                          <td
                                            key={`${page.id}-c-${rIdx}-${cIdx}`}
                                            colSpan={cell.colSpan}
                                            rowSpan={cell.rowSpan}
                                            dir={cell.isRtl ? "rtl" : "ltr"}
                                            className={`px-1.5 py-1 align-middle break-words ${
                                              cell.isTitleRow
                                                ? "bg-[#ECFDF3] text-[#14532D] font-bold text-[11px] py-2"
                                                : cell.isHeader
                                                ? "bg-[#F1F5F9] text-[#0F172A] font-bold"
                                                : cell.isLabel
                                                ? "bg-[#F8FAFC] text-[#334155] font-semibold"
                                                : cell.isFormulaResult
                                                ? "text-[#0F172A] font-medium"
                                                : "text-[#334155]"
                                            }`}
                                            style={{
                                              textAlign: cell.align,
                                              backgroundColor: st?.fillColor || undefined,
                                              color: st?.color || undefined,
                                              fontWeight: st?.bold || cell.isBold ? 700 : undefined,
                                              fontStyle: st?.italic ? "italic" : undefined,
                                              fontSize: st?.fontSize
                                                ? `${Math.max(8, Math.min(18, st.fontSize))}pt`
                                                : undefined,
                                              verticalAlign: st?.verticalAlign || undefined,
                                              borderTop: hasCustomBorders
                                                ? borderEdgeToCss(st?.borderTop, fallbackBorder)
                                                : fallbackBorder,
                                              borderRight: hasCustomBorders
                                                ? borderEdgeToCss(st?.borderRight, fallbackBorder)
                                                : fallbackBorder,
                                              borderBottom: hasCustomBorders
                                                ? borderEdgeToCss(st?.borderBottom, fallbackBorder)
                                                : fallbackBorder,
                                              borderLeft: hasCustomBorders
                                                ? borderEdgeToCss(st?.borderLeft, fallbackBorder)
                                                : fallbackBorder,
                                            }}
                                          >
                                            {cell.text || "\u00A0"}
                                          </td>
                                        );
                                      })}
                                    </tr>
                                  );
                                })}
                              </tbody>
                            </table>
                          </div>

                          {config.showHeaderFooter && (
                            <div className="flex items-center justify-between text-[9px] text-[#64748B] border-t border-[#E2E6EC] mt-3 pt-1.5">
                              <span>
                                {activeProfile.fileName} — {page.sheetName}
                              </span>
                              <span>Page {page.pageNumber} · Offline PDF</span>
                            </div>
                          )}
                        </div>
                          );
                        })()}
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
