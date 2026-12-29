import React from "react";
import { Check, Sparkles, X } from "lucide-react";
import type { AiAuditResult, SheetTemplate } from "../types";

interface OfflineAiCheckPanelProps {
  aiAuditResult: AiAuditResult;
  activeTemplate: SheetTemplate;
  onApplyAllAiSuggestions?: () => void;
  onApplyAiSuggestion?: (fieldKey: string, value: string) => void;
  onDismissAiAudit?: () => void;
}

/**
 * Displays the Offline AI Check verdict, human-readable funding narrative,
 * and one-click Apply / Clear suggestions cleanly above the extracted fields table.
 */
export const OfflineAiCheckPanel: React.FC<OfflineAiCheckPanelProps> = ({
  aiAuditResult,
  activeTemplate,
  onApplyAllAiSuggestions,
  onApplyAiSuggestion,
  onDismissAiAudit,
}) => {
  const actionableCount = aiAuditResult.findings.filter(
    (f) => f.fieldKey && (f.suggestedValue || f.action === "clear")
  ).length;

  return (
    <div className="mx-3 mt-2.5 p-3 bg-[#FAFBFD] border border-[#CBD5E1] rounded-md space-y-2 shrink-0 relative z-[1] max-h-[240px] overflow-y-auto">
      <div className="flex items-start justify-between gap-2">
        <div className="flex items-start gap-2 min-w-0">
          <Sparkles className="w-3.5 h-3.5 text-[#0C6B41] mt-0.5 shrink-0" aria-hidden="true" />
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
            {aiAuditResult.humanNarrative && (
              <p className="mt-1 text-[11px] font-medium text-[#0C6B41] bg-[#EFF7F3] border border-[#CBE7D8] rounded px-2 py-1 leading-snug">
                {aiAuditResult.humanNarrative}
              </p>
            )}
          </div>
        </div>
        <div className="flex items-center gap-1.5 shrink-0">
          {actionableCount > 1 && (
            <button
              type="button"
              onClick={onApplyAllAiSuggestions}
              title="Apply every recommended fix and clear action listed below in one click."
              className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-white bg-[#0C6B41] rounded hover:bg-[#095534] transition-colors whitespace-nowrap"
            >
              <Check className="w-3 h-3" aria-hidden="true" />
              Fix all
            </button>
          )}
          <button
            type="button"
            onClick={onDismissAiAudit}
            title="Hide this Offline AI Check panel. You can run AI Check again anytime."
            aria-label="Dismiss AI Check findings"
            className="p-1 text-[#64748B] hover:text-[#0F172A] rounded"
          >
            <X className="w-3.5 h-3.5" aria-hidden="true" />
          </button>
        </div>
      </div>

      {aiAuditResult.findings.length > 0 && (
        <div className="divide-y divide-[#E2E8F0] border-t border-[#E2E8F0] pt-1.5">
          {aiAuditResult.findings.map((finding, idx) => {
            const fieldLabel =
              activeTemplate.fields.find((f) => f.key === finding.fieldKey)?.label ||
              finding.fieldKey;
            const severityTag =
              finding.severity === "error"
                ? { label: "Error", cls: "text-[#B91C1C]" }
                : finding.severity === "warning"
                ? { label: "Review", cls: "text-[#B45309]" }
                : { label: "Info", cls: "text-[#0C6B41]" };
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
                  {finding.action === "clear" ? (
                    <p className="text-[#B45309] font-medium pl-3">
                      Action: Clear this field (keep blank)
                    </p>
                  ) : finding.suggestedValue ? (
                    <p className="text-[#0C6B41] font-mono pl-3 truncate">
                      Suggest: {finding.suggestedValue}
                    </p>
                  ) : null}
                </div>
                {finding.fieldKey && (finding.action === "clear" || finding.suggestedValue) && (
                  <button
                    type="button"
                    onClick={() =>
                      onApplyAiSuggestion?.(
                        finding.fieldKey,
                        finding.action === "clear" ? "" : finding.suggestedValue
                      )
                    }
                    title={
                      finding.action === "clear"
                        ? "Blank out this suspicious value so it does not pollute Excel."
                        : "Replace this field with the suggested corrected value."
                    }
                    className={`inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium rounded transition-colors whitespace-nowrap shrink-0 self-start sm:self-center border ${
                      finding.action === "clear"
                        ? "text-[#9A3412] bg-[#FFF7ED] border-[#FED7AA] hover:bg-[#FFEDD5]"
                        : "text-[#0C6B41] bg-[#EDF7F2] border-[#CBEAD9] hover:bg-[#D1FAE5]"
                    }`}
                  >
                    {finding.action === "clear" ? (
                      <X className="w-3 h-3" aria-hidden="true" />
                    ) : (
                      <Check className="w-3 h-3" aria-hidden="true" />
                    )}
                    {finding.action === "clear" ? "Clear" : "Apply"}
                  </button>
                )}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};
