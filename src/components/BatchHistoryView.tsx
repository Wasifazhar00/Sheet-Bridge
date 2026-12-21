import React, { useMemo, useState } from "react";
import {
  AlertTriangle,
  Check,
  Download,
  Eye,
  FileSpreadsheet,
  History,
  ListChecks,
  Search,
  ShieldCheck,
  Trash2,
} from "lucide-react";
import type { ActivityAction, ActivityLogEntry, BatchQueueItem } from "../types";

interface BatchHistoryViewProps {
  batchItems: BatchQueueItem[];
  activityLog: ActivityLogEntry[];
  activeWorkbookName: string | null;
  isTransferringBatch: boolean;
  onReviewBatchItem: (item: BatchQueueItem) => void;
  onApproveBatchItem: (id: string) => void;
  onApproveAllClean: () => void;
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
};

const STATUS_LABELS: Record<BatchQueueItem["status"], string> = {
  pending: "Pending review",
  approved: "Approved",
  transferred: "Transferred",
  "needs-ocr": "No text layer",
};

export const BatchHistoryView: React.FC<BatchHistoryViewProps> = ({
  batchItems,
  activityLog,
  activeWorkbookName,
  isTransferringBatch,
  onReviewBatchItem,
  onApproveBatchItem,
  onApproveAllClean,
  onRemoveBatchItem,
  onClearBatch,
  onTransferApprovedToSheet,
  onTransferApprovedToWorkbook,
  onClearActivityLog,
}) => {
  const [tab, setTab] = useState<"batch" | "history">("batch");
  const [historyFilter, setHistoryFilter] = useState("");
  const [actionFilter, setActionFilter] = useState<string>("all");

  const approvedItems = useMemo(
    () => batchItems.filter((b) => b.status === "approved"),
    [batchItems]
  );

  const cleanPendingCount = useMemo(
    () => batchItems.filter((b) => b.status === "pending" && b.errorCount === 0 && b.hasTextLayer).length,
    [batchItems]
  );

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

  return (
    <div className="space-y-4">
      {/* Header Switcher */}
      <div className="bg-white border border-[#E2E6EC] rounded-lg px-5 py-3.5 flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-1 p-0.5 bg-[#F1F5F9] rounded-md">
          <button
            type="button"
            onClick={() => setTab("batch")}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded transition-colors ${
              tab === "batch" ? "bg-white text-[#0F172A] shadow-sm" : "text-[#475569] hover:text-[#0F172A]"
            }`}
          >
            <ListChecks className="w-3.5 h-3.5" aria-hidden="true" />
            Batch Register ({batchItems.length})
          </button>
          <button
            type="button"
            onClick={() => setTab("history")}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded transition-colors ${
              tab === "history" ? "bg-white text-[#0F172A] shadow-sm" : "text-[#475569] hover:text-[#0F172A]"
            }`}
          >
            <History className="w-3.5 h-3.5" aria-hidden="true" />
            Activity History ({activityLog.length})
          </button>
        </div>

        {tab === "batch" && batchItems.length > 0 && (
          <div className="flex flex-wrap items-center gap-2">
            {cleanPendingCount > 0 && (
              <button
                type="button"
                onClick={onApproveAllClean}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] whitespace-nowrap"
              >
                <ShieldCheck className="w-3.5 h-3.5 text-[#106C43]" aria-hidden="true" />
                Approve {cleanPendingCount} clean
              </button>
            )}

            <button
              type="button"
              onClick={onTransferApprovedToSheet}
              disabled={approvedItems.length === 0 || isTransferringBatch}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#0F172A] bg-white border border-[#D4DAE3] rounded-md hover:bg-[#F8FAFC] disabled:opacity-45 whitespace-nowrap"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
              Add {approvedItems.length} Approved to Sheet
            </button>

            {activeWorkbookName && (
              <button
                type="button"
                onClick={onTransferApprovedToWorkbook}
                disabled={approvedItems.length === 0 || isTransferringBatch}
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] disabled:opacity-45 whitespace-nowrap"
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
        <div className="bg-white border border-[#E2E6EC] rounded-lg overflow-hidden">
          {batchItems.length === 0 ? (
            <div className="px-6 py-14 text-center">
              <p className="text-sm font-semibold text-[#0F172A]">No documents in batch queue</p>
              <p className="mt-1.5 text-xs text-[#64748B] max-w-md mx-auto">
                Drop one or multiple PDF account-opening forms on the Extract PDF screen. Every document appears here for review, validation, operator approval, and safe batch transfer to Excel.
              </p>
            </div>
          ) : (
            <>
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-[#FAFBFD] border-b border-[#ECEFF4]">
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
                    {batchItems.map((item) => {
                      const title =
                        item.extractedValues.title_of_account ||
                        item.extractedValues.vendor ||
                        "—";
                      const acc =
                        item.extractedValues.account_number ||
                        item.extractedValues.invoice_no ||
                        "";
                      return (
                        <tr key={item.id} className="hover:bg-[#FAFBFD]">
                          <td className="py-2.5 px-4 font-medium text-[#0F172A] max-w-[200px]">
                            <p className="truncate">{item.fileName}</p>
                            <p className="text-[11px] font-normal text-[#64748B]">
                              {item.templateName} · {item.filledCount}/{item.totalFields} fields
                            </p>
                          </td>
                          <td className="py-2.5 px-3 text-[#334155] whitespace-nowrap">
                            {item.applicantRole}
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
                            {!item.hasTextLayer ? (
                              <span className="inline-flex items-center gap-1 text-[#991B1B] font-medium">
                                <AlertTriangle className="w-3.5 h-3.5" />
                                Needs OCR
                              </span>
                            ) : item.errorCount > 0 ? (
                              <span className="text-[#991B1B] font-medium">
                                {item.errorCount} {item.errorCount === 1 ? "error" : "errors"}
                              </span>
                            ) : item.warningCount > 0 ? (
                              <span className="text-[#B45309] font-medium">
                                {item.warningCount} review
                              </span>
                            ) : (
                              <span className="text-[#106C43] font-medium">Valid</span>
                            )}
                          </td>
                          <td className="py-2.5 px-3 font-mono tabular-nums text-right text-[#334155]">
                            {item.avgConfidence}%
                          </td>
                          <td className="py-2.5 px-3 whitespace-nowrap">
                            <span
                              className={`text-[11px] font-medium ${
                                item.status === "transferred" || item.status === "approved"
                                  ? "text-[#106C43]"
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
                                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded hover:bg-[#F1F5F9]"
                                >
                                  <Eye className="w-3 h-3" />
                                  Review
                                </button>
                              )}
                              {item.status === "pending" && item.hasTextLayer && (
                                <button
                                  type="button"
                                  onClick={() => onApproveBatchItem(item.id)}
                                  className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-[#106C43] bg-[#ECFDF3] rounded hover:bg-[#D1FAE5]"
                                >
                                  <Check className="w-3 h-3" />
                                  Approve
                                </button>
                              )}
                              <button
                                type="button"
                                onClick={() => onRemoveBatchItem(item.id)}
                                aria-label={`Remove ${item.fileName}`}
                                className="p-1 text-[#94A3B8] hover:text-[#DC2626]"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
              <div className="px-4 py-2.5 border-t border-[#ECEFF4] bg-[#FAFBFD] flex items-center justify-between text-xs text-[#64748B]">
                <span>
                  Human-controlled transfer: only approved records move into Excel.
                </span>
                <button
                  type="button"
                  onClick={onClearBatch}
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
        <div className="bg-white border border-[#E2E6EC] rounded-lg overflow-hidden">
          <div className="px-4 py-3 border-b border-[#ECEFF4] flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-2 flex-1 min-w-[200px]">
              <div className="relative flex-1 max-w-xs">
                <Search className="w-3.5 h-3.5 text-[#64748B] absolute left-2.5 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={historyFilter}
                  onChange={(e) => setHistoryFilter(e.target.value)}
                  placeholder="Search actions or files..."
                  className="w-full pl-8 pr-2.5 py-1.5 text-xs bg-[#F8FAFC] border border-[#D4DAE3] rounded-md focus:outline-none focus:ring-2 focus:ring-[#106C43]/30"
                />
              </div>
              <select
                value={actionFilter}
                onChange={(e) => setActionFilter(e.target.value)}
                aria-label="Filter by action"
                className="px-2.5 py-1.5 text-xs bg-white border border-[#D4DAE3] rounded-md"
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
              <button
                type="button"
                onClick={onClearActivityLog}
                className="text-xs text-[#64748B] hover:text-[#DC2626]"
              >
                Clear log
              </button>
            )}
          </div>

          {filteredHistory.length === 0 ? (
            <p className="px-6 py-12 text-center text-xs text-[#64748B]">
              No matching activity logged yet.
            </p>
          ) : (
            <div className="overflow-x-auto max-h-[540px]">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-[#FAFBFD] border-b border-[#ECEFF4] sticky top-0 z-10">
                  <tr>
                    <th className="py-2 px-4 font-medium text-[#64748B] w-40">Time</th>
                    <th className="py-2 px-3 font-medium text-[#64748B] w-36">Action</th>
                    <th className="py-2 px-3 font-medium text-[#64748B]">Details</th>
                    <th className="py-2 px-4 font-medium text-[#64748B]">Target</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#F1F5F9]">
                  {filteredHistory.map((entry) => (
                    <tr key={entry.id} className="hover:bg-[#FAFBFD]">
                      <td className="py-2 px-4 font-mono text-[11px] text-[#64748B] whitespace-nowrap">
                        {new Date(entry.timestamp).toLocaleString()}
                      </td>
                      <td className="py-2 px-3 font-medium text-[#0F172A] whitespace-nowrap">
                        {ACTION_LABELS[entry.action] || entry.action}
                      </td>
                      <td className="py-2 px-3 text-[#334155]">{entry.summary}</td>
                      <td className="py-2 px-4 font-mono text-[11px] text-[#64748B] truncate max-w-[180px]">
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
