import React, { useEffect, useRef, useState } from "react";
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  Copy,
  MessageSquare,
  Play,
  RotateCcw,
  Send,
  ShieldCheck,
  X,
} from "lucide-react";
import type { WorkbookProfile } from "../types";
import {
  answerVerifierChatQuestion,
  type VerifierChatMessage,
  type WorkbookVerificationReport,
} from "../utils/workbookVerifier";

interface OfflineVerifierChatProps {
  open: boolean;
  onClose: () => void;
  profile: WorkbookProfile | null;
  report: WorkbookVerificationReport | null;
  isVerifying: boolean;
  extractedValues: Record<string, string>;
  recordLabel: string;
  onRunVerify: () => void;
}

const QUICK_PROMPTS = [
  "Verify all cells",
  "Label:Value cells",
  "Risky or wrong?",
  "Print area & layout",
  "Missing fields",
  "Formula links",
];

const WELCOME_MESSAGE = (): VerifierChatMessage => ({
  id: "welcome",
  role: "assistant",
  text: 'Offline PDF & Excel Verifier ready. Click "Test Fill & Verify" to run a safe in-memory fill check — I will re-read every filled cell (including Label:Value & row pairs), flag wrong-field risks, and confirm all form sheets & print areas stayed untouched.',
  timestamp: new Date().toISOString(),
});

export const OfflineVerifierChat: React.FC<OfflineVerifierChatProps> = ({
  open,
  onClose,
  profile,
  report,
  isVerifying,
  extractedValues,
  recordLabel,
  onRunVerify,
}) => {
  const [input, setInput] = useState("");
  const [copiedReport, setCopiedReport] = useState(false);
  const [messages, setMessages] = useState<VerifierChatMessage[]>([WELCOME_MESSAGE()]);
  const endRef = useRef<HTMLDivElement>(null);

  const handleCopyReport = async () => {
    if (!report) return;
    const lines = [
      `SheetBridge Verification Report — ${report.workbookName}`,
      `Status: ${report.overallStatus.toUpperCase()} · ${report.headline}`,
      `Target: ${report.masterSheetName} (Row ${report.targetRow}, ${report.mode})`,
      `Counts: ${report.tableCellsCount} table, ${report.inlineLabelCellsCount} Label:Value, ${report.pairSlotsCount} row pairs`,
      `Form sheets byte-identical: ${report.allFormSheetsByteIdentical ? "YES" : "NO"}`,
      `Print areas preserved: ${report.allPrintAreasPreserved ? "YES" : "NO"}`,
      "",
      ...report.allCellChecks.map(
        (c) => `[${c.status.toUpperCase()}] ${c.sheetName}!${c.cellRef} (${c.matchedLabel}) = "${c.readBackValue}" (${c.matchConfidence}%)`
      ),
    ];
    try {
      await navigator.clipboard.writeText(lines.join("\n"));
      setCopiedReport(true);
      window.setTimeout(() => setCopiedReport(false), 1800);
    } catch {
      // Clipboard unavailable in restricted browser context
    }
  };

  useEffect(() => {
    if (!report) return;
    setMessages((prev) => [
      ...prev,
      {
        id: `auto-${report.verifiedAt}`,
        role: "assistant",
        text: report.headline,
        highlights:
          report.riskyAssignments.length > 0
            ? report.riskyAssignments.slice(0, 8).map((r) => ({
                badge: `${r.cellRef} (${r.matchedLabel})`,
                detail: `${r.note} Value: "${r.readBackValue}"`,
                status: r.status,
              }))
            : report.allCellChecks.slice(0, 6).map((c) => ({
                badge: `${c.cellRef}`,
                detail: `${c.matchedLabel} = "${c.readBackValue}"`,
                status: "ok",
              })),
        timestamp: report.verifiedAt,
      },
    ]);
  }, [report?.verifiedAt]);

  useEffect(() => {
    endRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [messages.length, open]);

  if (!open) return null;

  const sendQuestion = (question: string) => {
    const trimmed = question.trim();
    if (!trimmed) return;
    const userMsg: VerifierChatMessage = {
      id: `user-${Date.now()}`,
      role: "user",
      text: trimmed,
      timestamp: new Date().toISOString(),
    };
    const botMsg = answerVerifierChatQuestion(trimmed, report, profile, extractedValues);
    setMessages((prev) => [...prev, userMsg, botMsg]);
    setInput("");
  };

  const formCheckCount = report ? report.printChecks.filter((p) => p.role === "form").length : 0;

  return (
    <div className="bg-white border border-[#CBD5E1] rounded-lg overflow-hidden shadow-sm">
      {/* Header */}
      <div className="px-4 py-2.5 bg-[#FAFBFD] border-b border-[#E2E6EC] flex flex-wrap items-center justify-between gap-2">
        <div className="flex items-center gap-2 min-w-0">
          <div className="w-7 h-7 rounded-md bg-[#ECFDF3] text-[#106C43] flex items-center justify-center shrink-0">
            <MessageSquare className="w-3.5 h-3.5" aria-hidden="true" />
          </div>
          <div className="min-w-0">
            <h3 className="text-xs font-semibold text-[#0F172A]">
              Offline Verifier Assistant
            </h3>
            <p className="text-[10px] text-[#64748B] truncate">
              100% local · {recordLabel || "No record"} · {profile?.masterSheetName || "No workbook"}
            </p>
          </div>
        </div>

        <div className="flex items-center gap-1.5">
          {report && (
            <button
              type="button"
              onClick={handleCopyReport}
              title="Copy verification report summary"
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-[#334155] bg-white border border-[#D4DAE3] rounded hover:bg-[#F1F5F9] whitespace-nowrap"
            >
              {copiedReport ? (
                <Check className="w-3 h-3 text-[#106C43]" aria-hidden="true" />
              ) : (
                <Copy className="w-3 h-3" aria-hidden="true" />
              )}
              {copiedReport ? "Copied" : "Copy"}
            </button>
          )}
          <button
            type="button"
            onClick={() => setMessages([WELCOME_MESSAGE()])}
            disabled={messages.length <= 1}
            title="Clear chat history"
            aria-label="Clear chat history"
            className="p-1 text-[#64748B] hover:text-[#0F172A] disabled:opacity-35 rounded hover:bg-[#F1F5F9]"
          >
            <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
          </button>
          <button
            type="button"
            onClick={onRunVerify}
            disabled={!profile || isVerifying}
            className="inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-medium text-white bg-[#106C43] rounded hover:bg-[#0D5A37] disabled:opacity-45 whitespace-nowrap"
          >
            <Play className="w-3 h-3" aria-hidden="true" />
            {isVerifying ? "Verifying..." : "Test Fill & Verify"}
          </button>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close verifier assistant"
            className="p-1 text-[#64748B] hover:text-[#0F172A] rounded hover:bg-[#F1F5F9]"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      </div>

      {/* Live Verification Status Strip */}
      {report && (
        <div className="px-4 py-2 border-b border-[#ECEFF4] bg-[#F8FAFC] flex flex-wrap items-center gap-x-4 gap-y-1 text-[11px]">
          <span
            className={`inline-flex items-center gap-1 font-semibold ${
              report.overallStatus === "pass"
                ? "text-[#14532D]"
                : report.overallStatus === "warning"
                ? "text-[#92400E]"
                : "text-[#991B1B]"
            }`}
          >
            {report.overallStatus === "pass" ? (
              <CheckCircle2 className="w-3.5 h-3.5 text-[#106C43]" aria-hidden="true" />
            ) : (
              <AlertTriangle className="w-3.5 h-3.5 text-[#B45309]" aria-hidden="true" />
            )}
            {report.exactReadBackMatches}/{report.totalWrittenCells} cells verified
          </span>
          <span className="text-[#475569]">
            Table: <strong className="text-[#0F172A]">{report.tableCellsCount}</strong> · Label:Value:{" "}
            <strong className="text-[#0F172A]">{report.inlineLabelCellsCount}</strong> · Row pairs:{" "}
            <strong className="text-[#0F172A]">{report.pairSlotsCount}</strong>
          </span>
          <span
            className={`inline-flex items-center gap-1 font-medium ${
              report.allFormSheetsByteIdentical && report.allPrintAreasPreserved
                ? "text-[#106C43]"
                : "text-[#991B1B]"
            }`}
          >
            <ShieldCheck className="w-3.5 h-3.5" aria-hidden="true" />
            {formCheckCount} form sheet{formCheckCount === 1 ? "" : "s"} &amp; print areas{" "}
            {report.allFormSheetsByteIdentical && report.allPrintAreasPreserved
              ? "100% untouched"
              : "CHANGED"}
          </span>
        </div>
      )}

      {/* Quick Question Buttons */}
      <div className="px-4 py-2 border-b border-[#ECEFF4] bg-white flex flex-wrap gap-1.5">
        {QUICK_PROMPTS.map((prompt) => (
          <button
            key={prompt}
            type="button"
            onClick={() => sendQuestion(prompt)}
            className="px-2 py-0.5 text-[10px] font-medium text-[#334155] bg-[#F1F5F9] hover:bg-[#DCFCE7] hover:text-[#14532D] rounded border border-[#E2E6EC] transition-colors"
          >
            {prompt}
          </button>
        ))}
      </div>

      {/* Chat Messages */}
      <div className="px-4 py-3 space-y-2.5 max-h-60 overflow-y-auto bg-[#FAFBFD] text-xs">
        {messages.map((m) => (
          <div
            key={m.id}
            className={`flex ${m.role === "user" ? "justify-end" : "justify-start"}`}
          >
            <div
              className={`max-w-[92%] rounded-md px-3 py-2 space-y-1.5 ${
                m.role === "user"
                  ? "bg-[#106C43] text-white"
                  : "bg-white border border-[#E2E6EC] text-[#0F172A]"
              }`}
            >
              <p className="text-[11px] leading-relaxed">{m.text}</p>
              {m.highlights && m.highlights.length > 0 && (
                <div className="space-y-1 pt-1 border-t border-[#ECEFF4]">
                  {m.highlights.map((h, i) => (
                    <div
                      key={`${m.id}-${i}`}
                      className="flex flex-wrap items-baseline justify-between gap-2 text-[10px]"
                    >
                      <span
                        className={`font-mono font-semibold ${
                          h.status === "error"
                            ? "text-[#991B1B]"
                            : h.status === "warning"
                            ? "text-[#92400E]"
                            : "text-[#14532D]"
                        }`}
                      >
                        {h.badge}
                      </span>
                      <span className="text-[#475569] flex-1 min-w-[140px] text-right truncate" title={h.detail}>
                        {h.detail}
                      </span>
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        ))}
        <div ref={endRef} />
      </div>

      {/* Input */}
      <form
        onSubmit={(e) => {
          e.preventDefault();
          sendQuestion(input);
        }}
        className="px-3 py-2 border-t border-[#E2E6EC] bg-white flex items-center gap-2"
      >
        <input
          type="text"
          value={input}
          onChange={(e) => setInput(e.target.value)}
          placeholder='Ask e.g. "check CNIC", "Label:Value cells", "print area"...'
          className="flex-1 px-2.5 py-1.5 text-xs bg-[#F8FAFC] border border-[#D4DAE3] rounded focus:outline-none focus:ring-2 focus:ring-[#106C43]/30"
        />
        <button
          type="submit"
          disabled={!input.trim()}
          aria-label="Send question"
          className="inline-flex items-center gap-1 px-3 py-1.5 text-xs font-medium text-white bg-[#106C43] rounded hover:bg-[#0D5A37] disabled:opacity-40"
        >
          <Send className="w-3 h-3" aria-hidden="true" />
          Ask
        </button>
      </form>
    </div>
  );
};
