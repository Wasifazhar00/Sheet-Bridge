import React, { useMemo, useState } from "react";
import {
  AlertTriangle,
  Check,
  Download,
  Eye,
  FileSpreadsheet,
  History,
  ListChecks,
  Printer,
  Search,
  ShieldCheck,
  Trash2,
} from "lucide-react";
import type {
  ActivityAction,
  ActivityLogEntry,
  ApplicantRole,
  BatchQueueItem,
  MasterRow,
} from "../types";
import { getDuplicateSignatures } from "../utils/validation";

interface BatchHistoryViewProps {
  batchItems: BatchQueueItem[];
  activityLog: ActivityLogEntry[];
  existingMasterRows: MasterRow[];
  activeWorkbookName: string | null;
  isTransferringBatch: boolean;
  onReviewBatchItem: (item: BatchQueueItem) => void;
  onReprintBatchItem?: (item: BatchQueueItem) => void;
  onApproveBatchItem: (id: string) => void;
  onApproveAllClean: () => void;
  onUpdateBatchItemRole: (id: string, role: ApplicantRole) => void;
  onRemoveBatchItem: (id: string) => void;
  onClearBatch: () => void;
  onTransferApprovedToSheet: () => void;
  onTransferApprovedToWorkbook: () => void;
  onClearActivityLog: () => void;
}

const ACTION_LABELS: Record<ActivityAction, string> = {
  "pdf-imported": "PDF Imported",
  "field-edited": "Field Edited",
  "rule-learned": "Rule Learned",
  "record-approved": "Approved",
  "row-added": "Row Added",
  "row-updated": "Row Updated",
  "workbook-studied": "Workbook Studied",
  "workbook-filled": "Workbook Filled",
  "batch-transferred": "Batch Transfer",
  "backup-exported": "Backup Exported",
  "backup-restored": "Backup Restored",
  "ai-read": "Mini AI Read",
  "ai-audit": "Offline AI Check",
  "ai-mapped": "Offline AI Map",
  "forms-pdf-exported": "Forms PDF Export",
};

const STATUS_LABELS: Record<BatchQueueItem["status"], string> = {
  pending: "Pending review",
  approved: "Approved",
  transferred: "Transferred",
  "needs-ocr": "No text layer",
};

const APPLICANT_ROLES: ApplicantRole[] = [
  "Primary Applicant",
  "Joint Applicant 2",
  "Joint Applicant 3",
  "Authorized Signatory",
];

function downloadCsvFile(fileName: string, headers: string[], rows: string[][]): void {
  const escape = (val: string) => {
    const s = String(val ?? "");
    if (/[",\r\n]/.test(s)) return `"${s.replace(/"/g, '""')}"`;
    return s;
  };
  const csv = [
    headers.map(escape).join(","),
    ...rows.map((r) => r.map(escape).join(",")),
  ].join("\r\n");
  const blob = new Blob([`\uFEFF${csv}`], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export const BatchHistoryView: React.FC<BatchHistoryViewProps> = ({
  batchItems,
  activityLog,
  existingMasterRows,
  activeWorkbookName,
  isTransferringBatch,
  onReviewBatchItem,
  onReprintBatchItem,
  onApproveBatchItem,
  onApproveAllClean,
  onUpdateBatchItemRole,
  onRemoveBatchItem,
  onClearBatch,
  onTransferApprovedToSheet,
  onTransferApprovedToWorkbook,
  onClearActivityLog,
}) => {
  const [tab, setTab] = useState<"batch" | "history">("batch");
  const [batchFilter, setBatchFilter] = useState<"all" | "pending" | "issues" | "approved" | "transferred">("all");
  const [batchSearch, setBatchSearch] = useState("");
  const [historyFilter, setHistoryFilter] = useState("");
  const [actionFilter, setActionFilter] = useState<string>("all");

  const approvedItems = useMemo(
    () => batchItems.filter((b) => b.status === "approved"),
    [batchItems]
  );

  const cleanPendingCount = useMemo(
    () =>
      batchItems.filter(
        (b) => b.status === "pending" && b.errorCount === 0 && (b.hasTextLayer || b.ocrUsed)
      ).length,
    [batchItems]
  );

  const issueCount = useMemo(
    () =>
      batchItems.filter(
        (b) => !(b.hasTextLayer || b.ocrUsed) || b.errorCount > 0 || b.warningCount > 0
      ).length,
    [batchItems]
  );

  // Detect duplicate Account# / IBAN / CNIC across batch queue AND existing Master Sheet rows
  const duplicateReasons = useMemo(() => {
    const masterSigs = new Set<string>();
    for (const r of existingMasterRows) {
      for (const sig of getDuplicateSignatures(r.values)) {
        masterSigs.add(sig);
      }
    }

    const batchCounts = new Map<string, number>();
    for (const item of batchItems) {
      for (const sig of getDuplicateSignatures(item.extractedValues)) {
        batchCounts.set(sig, (batchCounts.get(sig) || 0) + 1);
      }
    }

    const reasons = new Map<string, string>();
    for (const item of batchItems) {
      const sigs = getDuplicateSignatures(item.extractedValues);
      if (item.status === "transferred") continue;
      if (sigs.some((s) => masterSigs.has(s))) {
        reasons.set(item.id, "In Master Sheet");
      } else if (sigs.some((s) => (batchCounts.get(s) || 0) > 1)) {
        reasons.set(item.id, "Duplicate in queue");
      }
    }
    return reasons;
  }, [batchItems, existingMasterRows]);

  const filteredBatchItems = useMemo(() => {
    const q = batchSearch.trim().toLowerCase();
    return batchItems.filter((item) => {
      if (batchFilter === "pending" && item.status !== "pending") return false;
      if (batchFilter === "approved" && item.status !== "approved") return false;
      if (batchFilter === "transferred" && item.status !== "transferred") return false;
      if (
        batchFilter === "issues" &&
        (item.hasTextLayer || item.ocrUsed) &&
        item.errorCount === 0 &&
        item.warningCount === 0 &&
        !duplicateReasons.has(item.id)
      ) {
        return false;
      }
      if (!q) return true;
      return (
        item.fileName.toLowerCase().includes(q) ||
        item.templateName.toLowerCase().includes(q) ||
        item.applicantRole.toLowerCase().includes(q) ||
        Object.values(item.extractedValues).some((v) => v.toLowerCase().includes(q))
      );
    });
  }, [batchItems, batchFilter, batchSearch, duplicateReasons]);

  const filteredHistory = useMemo(() => {
    const q = historyFilter.trim().toLowerCase();
    return activityLog.filter((entry) => {
      if (actionFilter !== "all" && entry.action !== actionFilter) return false;
      if (!q) return true;
      return (
        entry.summary.toLowerCase().includes(q) ||
        (entry.target || "").toLowerCase().includes(q)
      );
    });
  }, [activityLog, historyFilter, actionFilter]);

  const handleExportBatchCsv = () => {
    const headers = [
      "File Name",
      "Template",
      "Applicant Role",
      "Title / Name",
      "Account Number",
      "CNIC",
      "Confidence %",
      "Errors",
      "Warnings",
      "Duplicate Flag",
      "Status",
    ];
    const csvRows = filteredBatchItems.map((item) => [
      item.fileName,
      item.templateName,
      item.applicantRole,
      item.extractedValues.title_of_account || item.extractedValues.vendor || "",
      item.extractedValues.account_number || item.extractedValues.invoice_no || "",
      item.extractedValues.identity_no || "",
      String(item.avgConfidence),
      String(item.errorCount),
      String(item.warningCount),
      duplicateReasons.get(item.id) || "",
      STATUS_LABELS[item.status],
    ]);
    const now = new Date();
    const stamp = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
    downloadCsvFile(`SheetBridge_Batch_Register_${stamp}.csv`, headers, csvRows);
  };

  const handleExportHistoryCsv = () => {
    const headers = ["Timestamp", "Action", "Summary", "Target"];
    const csvRows = filteredHistory.map((e) => [
      new Date(e.timestamp).toLocaleString(),
      ACTION_LABELS[e.action] || e.action,
      e.summary,
      e.target || "",
    ]);
    const now = new Date();
    const stamp = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
    downloadCsvFile(`SheetBridge_Activity_Log_${stamp}.csv`, headers, csvRows);
  };

  return (
    <div className="space-y-4">
      {/* Header Switcher */}
      <div className="bg-white border border-[#E2E8F0] rounded-xl px-5 py-3.5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-1 p-0.5 bg-[#E2E8F0]/60 rounded-lg">
          <button
            type="button"
            onClick={() => setTab("batch")}
            title="View all queued PDFs waiting for review, approval, or transfer into Excel"
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md transition-colors ${
              tab === "batch" ? "bg-white text-[#0F172A] shadow-sm" : "text-[#475569] hover:text-[#0F172A]"
            }`}
          >
            <ListChecks className="w-3.5 h-3.5" aria-hidden="true" />
            Batch Register ({batchItems.length})
          </button>
          <button
            type="button"
            onClick={() => setTab("history")}
            title="View a timestamped audit log of every extraction, approval, Excel fill, and PDF export"
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md transition-colors ${
              tab === "history" ? "bg-white text-[#0F172A] shadow-sm" : "text-[#475569] hover:text-[#0F172A]"
            }`}
          >
            <History className="w-3.5 h-3.5" aria-hidden="true" />
            Activity History ({activityLog.length})
          </button>
        </div>

        {tab === "batch" && batchItems.length > 0 && (
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handleExportBatchCsv}
              title="Download this batch queue summary as a CSV spreadsheet for daily branch reporting"
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-[#334155] bg-white border border-[#CBD5E1] rounded-lg hover:bg-[#F8FAFC] whitespace-nowrap transition-colors"
            >
              <Download className="w-3.5 h-3.5" aria-hidden="true" />
              CSV
            </button>

            {cleanPendingCount > 0 && (
              <button
                type="button"
                onClick={onApproveAllClean}
                title="Approve every pending PDF that has zero errors or review warnings in one click"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#334155] bg-white border border-[#CBD5E1] rounded-lg hover:bg-[#F8FAFC] whitespace-nowrap transition-colors"
              >
                <ShieldCheck className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                Approve {cleanPendingCount} clean
              </button>
            )}

            <button
              type="button"
              onClick={onTransferApprovedToSheet}
              disabled={approvedItems.length === 0 || isTransferringBatch}
              title="Append all approved queued customers as rows inside your local Master Sheet register"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#0F172A] bg-white border border-[#CBD5E1] rounded-lg hover:bg-[#F8FAFC] disabled:opacity-45 whitespace-nowrap transition-colors"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
              Add {approvedItems.length} Approved to Sheet
            </button>

            {activeWorkbookName && (
              <button
                type="button"
                onClick={onTransferApprovedToWorkbook}
                disabled={approvedItems.length === 0 || isTransferringBatch}
                title="Write all approved batch records into your active Excel workbook (.xlsx) in one go"
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-medium text-white bg-[#0C6B41] rounded-lg hover:bg-[#095534] disabled:opacity-45 whitespace-nowrap transition-colors"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                {isTransferringBatch
                  ? "Filling..."
                  : `Fill ${approvedItems.length} into .xlsx`}
              </button>
            )}
          </div>
        )}
      </div>

      {/* Batch Register Table */}
      {tab === "batch" && (
        <div className="bg-white border border-[#E2E8F0] rounded-xl overflow-hidden">
          {batchItems.length === 0 ? (
            <div className="px-6 py-14 text-center">
              <div className="w-12 h-12 mx-auto rounded-xl bg-[#EDF7F2] text-[#0C6B41] flex items-center justify-center">
                <ListChecks className="w-6 h-6" aria-hidden="true" />
              </div>
              <p className="mt-4 text-base font-semibold text-[#0F172A] tracking-tight">
                No documents in batch queue
              </p>
              <p className="mt-1.5 text-xs text-[#64748B] max-w-md mx-auto leading-relaxed">
                Drop one or multiple PDF forms in Extract PDF. Every document appears here for review, duplicate checking, approval, and safe transfer to Excel.
              </p>
            </div>
          ) : (
            <>
              {/* Filter + Search + Live Summary */}
              <div className="px-4 py-3 border-b border-[#E2E8F0] bg-[#F8FAFC] flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap items-center gap-2">
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-[#64748B] absolute left-2.5 top-1/2 -translate-y-1/2" aria-hidden="true" />
                    <input
                      type="text"
                      value={batchSearch}
                      onChange={(e) => setBatchSearch(e.target.value)}
                      placeholder="Filter file, CNIC, account..."
                      className="w-48 sm:w-56 pl-8 pr-2.5 py-1.5 text-xs bg-white border border-[#CBD5E1] rounded-lg focus:outline-none focus:border-[#0C6B41]"
                    />
                  </div>
                  <div className="flex items-center gap-0.5 p-0.5 bg-[#E2E8F0]/60 rounded-lg">
                    {(
                      [
                        { id: "all", label: `All (${batchItems.length})` },
                        { id: "pending", label: "Pending" },
                        { id: "issues", label: `Issues (${issueCount})` },
                        { id: "approved", label: `Approved (${approvedItems.length})` },
                        { id: "transferred", label: "Done" },
                      ] as const
                    ).map((f) => (
                      <button
                        key={f.id}
                        type="button"
                        onClick={() => setBatchFilter(f.id)}
                        title={`Show only ${f.id === "all" ? "all queued PDFs" : f.id === "issues" ? "PDFs with errors or warnings" : f.id === "transferred" ? "already transferred PDFs" : `${f.id} PDFs`}`}
                        className={`px-2.5 py-1 text-[11px] font-medium rounded-md transition-colors whitespace-nowrap ${
                          batchFilter === f.id
                            ? "bg-white text-[#0F172A] shadow-sm"
                            : "text-[#475569] hover:text-[#0F172A]"
                        }`}
                      >
                        {f.label}
                      </button>
                    ))}
                  </div>
                </div>

                {duplicateReasons.size > 0 && (
                  <span className="inline-flex items-center gap-1.5 text-[11px] font-medium text-[#B45309]">
                    <AlertTriangle className="w-3.5 h-3.5" aria-hidden="true" />
                    {duplicateReasons.size} possible {duplicateReasons.size === 1 ? "duplicate" : "duplicates"}
                  </span>
                )}
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-[#F8FAFC] border-b border-[#E2E8F0]">
                    <tr>
                      <th className="py-2.5 px-4 font-medium text-[#64748B]">Document</th>
                      <th className="py-2.5 px-3 font-medium text-[#64748B]">Applicant Role</th>
                      <th className="py-2.5 px-3 font-medium text-[#64748B]">Account / Name</th>
                      <th className="py-2.5 px-3 font-medium text-[#64748B]">Validation</th>
                      <th className="py-2.5 px-3 font-medium text-[#64748B] text-right">Conf.</th>
                      <th className="py-2.5 px-3 font-medium text-[#64748B]">Status</th>
                      <th className="py-2.5 px-4 font-medium text-[#64748B] text-right">Actions</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#F1F5F9]">
                    {filteredBatchItems.length === 0 ? (
                      <tr>
                        <td colSpan={7} className="py-10 text-center text-xs text-[#64748B]">
                          No queued documents match your current filter.
                        </td>
                      </tr>
                    ) : (
                      filteredBatchItems.map((item) => {
                        const title =
                          item.extractedValues.title_of_account ||
                          item.extractedValues.vendor ||
                          "—";
                        const acc =
                          item.extractedValues.account_number ||
                          item.extractedValues.invoice_no ||
                          "";
                        const dupReason = duplicateReasons.get(item.id);
                        return (
                          <tr key={item.id} className={dupReason ? "bg-[#FFFBEB]/60 hover:bg-[#FEF3C7]/40" : "hover:bg-[#F8FAFC]"}>
                            <td className="py-2.5 px-4 font-medium text-[#0F172A] max-w-[210px]">
                              <p className="truncate">{item.fileName}</p>
                              <p className="text-[11px] font-normal text-[#64748B] tabular-nums">
                                {item.templateName} · {item.filledCount}/{item.totalFields} fields
                                {item.ocrUsed
                                  ? ` · OCR${typeof item.ocrConfidence === "number" ? ` ${item.ocrConfidence}%` : ""}`
                                  : ""}
                              </p>
                            </td>
                            <td className="py-2.5 px-3 whitespace-nowrap">
                              <select
                                value={item.applicantRole}
                                disabled={item.status === "transferred"}
                                onChange={(e) => onUpdateBatchItemRole(item.id, e.target.value as ApplicantRole)}
                                aria-label={`Applicant role for ${item.fileName}`}
                                className="px-2 py-1 text-[11px] text-[#334155] bg-white border border-[#E2E8F0] rounded-lg disabled:opacity-60 focus:outline-none focus:border-[#0C6B41]"
                              >
                                {APPLICANT_ROLES.map((role) => (
                                  <option key={role} value={role}>
                                    {role}
                                  </option>
                                ))}
                              </select>
                              {item.incomeStatus && (
                                <p
                                  title={item.incomeStatus.reason}
                                  className={`mt-1 text-[10px] font-medium ${
                                    item.incomeStatus.isDependent ? "text-[#B45309]" : "text-[#0C6B41]"
                                  }`}
                                >
                                  {item.incomeStatus.statusLabel}
                                </p>
                              )}
                            </td>
                            <td className="py-2.5 px-3 max-w-[190px]">
                              <p dir="auto" className="text-[#0F172A] truncate">
                                {title}
                              </p>
                              {acc && (
                                <p className="text-[11px] font-mono text-[#64748B] truncate">
                                  {acc}
                                </p>
                              )}
                            </td>
                            <td className="py-2.5 px-3 whitespace-nowrap">
                              <div className="space-y-0.5">
                                {!(item.hasTextLayer || item.ocrUsed) ? (
                                  <span className="inline-flex items-center gap-1 text-[#991B1B] font-medium">
                                    <AlertTriangle className="w-3.5 h-3.5" />
                                    No readable text
                                  </span>
                                ) : item.errorCount > 0 ? (
                                  <span className="text-[#991B1B] font-medium block">
                                    {item.errorCount} {item.errorCount === 1 ? "error" : "errors"}
                                  </span>
                                ) : item.warningCount > 0 ? (
                                  <span className="text-[#B45309] font-medium block">
                                    {item.warningCount} review
                                  </span>
                                ) : (
                                  <span className="text-[#0C6B41] font-medium block">Valid</span>
                                )}
                                {dupReason && (
                                  <span className="text-[10px] font-medium text-[#B45309] block">
                                    {dupReason}
                                  </span>
                                )}
                              </div>
                            </td>
                            <td className="py-2.5 px-3 font-mono tabular-nums text-right text-[#334155]">
                              {item.avgConfidence}%
                            </td>
                            <td className="py-2.5 px-3 whitespace-nowrap">
                              <span
                                className={`text-[11px] font-medium ${
                                  item.status === "transferred" || item.status === "approved"
                                    ? "text-[#0C6B41]"
                                    : item.status === "needs-ocr"
                                    ? "text-[#991B1B]"
                                    : "text-[#64748B]"
                                }`}
                              >
                                {STATUS_LABELS[item.status]}
                              </span>
                            </td>
                            <td className="py-2.5 px-4 text-right whitespace-nowrap">
                              <div className="inline-flex items-center gap-1.5">
                                {item.pdfDoc && (
                                  <button
                                    type="button"
                                    onClick={() => onReviewBatchItem(item)}
                                    title="Open this PDF inside Extract PDF to inspect, fix, or teach its extracted fields"
                                    className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-[#334155] bg-white border border-[#CBD5E1] rounded-md hover:bg-[#F1F5F9]"
                                  >
                                    <Eye className="w-3 h-3" />
                                    Review
                                  </button>
                                )}
                                {onReprintBatchItem && (
                                  <button
                                    type="button"
                                    onClick={() => onReprintBatchItem(item)}
                                    title="Re-open saved customer in Forms PDF to edit fields or regenerate packet without re-uploading PDF"
                                    className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-[#0C6B41] bg-[#EDF7F2] border border-[#CBEAD9] rounded-md hover:bg-[#DEF2E7]"
                                  >
                                    <Printer className="w-3 h-3" />
                                    Forms
                                  </button>
                                )}
                                {item.status === "pending" && (item.hasTextLayer || item.ocrUsed) && (
                                  <button
                                    type="button"
                                    onClick={() => onApproveBatchItem(item.id)}
                                    title="Mark this customer record as verified and ready to transfer into Excel"
                                    className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-[#0C6B41] bg-[#EDF7F2] rounded-md hover:bg-[#DEF2E7]"
                                  >
                                    <Check className="w-3 h-3" />
                                    Approve
                                  </button>
                                )}
                                <button
                                  type="button"
                                  onClick={() => onRemoveBatchItem(item.id)}
                                  title={`Remove "${item.fileName}" from this batch queue (does not affect already-exported Excel files)`}
                                  aria-label={`Remove ${item.fileName}`}
                                  className="p-1 text-[#94A3B8] hover:text-[#DC2626]"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </div>
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
              <div className="px-4 py-2.5 border-t border-[#E2E8F0] bg-[#F8FAFC] flex flex-wrap items-center justify-between gap-2 text-xs text-[#64748B]">
                <span>
                  Human-controlled transfer: only approved records move into Excel · Use Alt+← / Alt+→ inside Extract view to step through queued PDFs.
                </span>
                <button
                  type="button"
                  onClick={onClearBatch}
                  title="Remove all items from this batch queue to start a fresh set of PDFs"
                  className="text-[#64748B] hover:text-[#DC2626]"
                >
                  Clear queue
                </button>
              </div>
            </>
          )}
        </div>
      )}

      {/* Activity History Audit Log */}
      {tab === "history" && (
        <div className="bg-white border border-[#E2E8F0] rounded-xl overflow-hidden">
          <div className="px-4 py-3 border-b border-[#E2E8F0] flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-2 flex-1 min-w-[200px]">
              <div className="relative flex-1 max-w-xs">
                <Search className="w-3.5 h-3.5 text-[#64748B] absolute left-2.5 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={historyFilter}
                  onChange={(e) => setHistoryFilter(e.target.value)}
                  placeholder="Search actions or files..."
                  className="w-full pl-8 pr-2.5 py-1.5 text-xs bg-[#F8FAFC] border border-[#CBD5E1] rounded-lg focus:outline-none focus:border-[#0C6B41] focus:bg-white"
                />
              </div>
              <select
                value={actionFilter}
                onChange={(e) => setActionFilter(e.target.value)}
                aria-label="Filter by action"
                className="px-2.5 py-1.5 text-xs bg-[#F8FAFC] border border-[#CBD5E1] rounded-lg focus:outline-none focus:border-[#0C6B41]"
              >
                <option value="all">All events</option>
                {Object.entries(ACTION_LABELS).map(([k, label]) => (
                  <option key={k} value={k}>
                    {label}
                  </option>
                ))}
              </select>
            </div>

            {activityLog.length > 0 && (
              <div className="flex items-center gap-3">
                <button
                  type="button"
                  onClick={handleExportHistoryCsv}
                  title="Download the timestamped activity history log as a CSV spreadsheet for audit records"
                  className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-[#334155] bg-white border border-[#CBD5E1] rounded-lg hover:bg-[#F8FAFC]"
                >
                  <Download className="w-3.5 h-3.5" aria-hidden="true" />
                  Export CSV
                </button>
                <button
                  type="button"
                  onClick={onClearActivityLog}
                  title="Clear all saved activity history entries from this device"
                  className="text-xs text-[#64748B] hover:text-[#DC2626]"
                >
                  Clear log
                </button>
              </div>
            )}
          </div>

          {filteredHistory.length === 0 ? (
            <p className="px-6 py-12 text-center text-xs text-[#64748B]">
              No matching activity logged yet.
            </p>
          ) : (
            <div className="overflow-x-auto max-h-[540px]">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-[#F8FAFC] border-b border-[#E2E8F0] sticky top-0 z-10">
                  <tr>
                    <th className="py-2.5 px-4 font-medium text-[#64748B] w-40">Time</th>
                    <th className="py-2.5 px-3 font-medium text-[#64748B] w-36">Action</th>
                    <th className="py-2.5 px-3 font-medium text-[#64748B]">Details</th>
                    <th className="py-2.5 px-4 font-medium text-[#64748B]">Target</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#F1F5F9]">
                  {filteredHistory.map((entry) => (
                    <tr key={entry.id} className="hover:bg-[#F8FAFC]">
                      <td className="py-2.5 px-4 font-mono text-[11px] text-[#64748B] whitespace-nowrap">
                        {new Date(entry.timestamp).toLocaleString()}
                      </td>
                      <td className="py-2.5 px-3 font-medium text-[#0F172A] whitespace-nowrap">
                        {ACTION_LABELS[entry.action] || entry.action}
                      </td>
                      <td className="py-2.5 px-3 text-[#334155]">{entry.summary}</td>
                      <td className="py-2.5 px-4 font-mono text-[11px] text-[#64748B] truncate max-w-[180px]">
                        {entry.target || "—"}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
