import React, { useMemo, useState } from "react";
import { Check, GitCompare, Plus, X } from "lucide-react";
import type { MasterRow, RowFieldDiff, SheetTemplate } from "../types";
import { computeRowDiff } from "../utils/extractor";

interface CompareUpdatePanelProps {
  template: SheetTemplate;
  existingRow: MasterRow;
  matchedBy: string;
  incomingValues: Record<string, string>;
  sourceFileName: string;
  onApplyUpdate: (selectedKeys: string[]) => void;
  onAddAsNewRow: () => void;
  onCancel: () => void;
}

export const CompareUpdatePanel: React.FC<CompareUpdatePanelProps> = ({
  template,
  existingRow,
  matchedBy,
  incomingValues,
  sourceFileName,
  onApplyUpdate,
  onAddAsNewRow,
  onCancel,
}) => {
  const diffs: RowFieldDiff[] = useMemo(
    () => computeRowDiff(incomingValues, existingRow, template),
    [incomingValues, existingRow, template]
  );

  const [showUnchanged, setShowUnchanged] = useState(false);

  // Default: select all "new" (fills blanks safely) and "changed" non-empty incoming fields
  const [selectedKeys, setSelectedKeys] = useState<Set<string>>(() => {
    const initial = new Set<string>();
    for (const d of diffs) {
      if (d.status === "new" || d.status === "changed") {
        initial.add(d.key);
      }
    }
    return initial;
  });

  const visibleDiffs = showUnchanged
    ? diffs
    : diffs.filter((d) => d.status !== "same");

  const changedCount = diffs.filter((d) => d.status !== "same").length;

  const toggleKey = (key: string) => {
    setSelectedKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const selectAllChanges = () => {
    setSelectedKeys(
      new Set(diffs.filter((d) => d.status !== "same").map((d) => d.key))
    );
  };

  const selectBlanksOnly = () => {
    setSelectedKeys(
      new Set(diffs.filter((d) => d.status === "new").map((d) => d.key))
    );
  };

  const selectNone = () => {
    setSelectedKeys(new Set());
  };

  return (
    <div className="bg-white border border-[#CBD5E1] rounded-lg overflow-hidden shadow-sm">
      {/* Header */}
      <div className="px-5 py-3.5 border-b border-[#E2E8F0] bg-[#F8FAFC] flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-start gap-3 min-w-0">
          <div className="w-8 h-8 rounded-md bg-[#EDF7F2] text-[#0C6B41] flex items-center justify-center shrink-0">
            <GitCompare className="w-4 h-4" aria-hidden="true" />
          </div>
          <div className="min-w-0">
            <h3 className="text-sm font-semibold text-[#0F172A]">
              Compare with existing Master Sheet row
            </h3>
            <p className="text-xs text-[#64748B] truncate">
              Matched by <strong>{matchedBy}</strong>
              <span className="mx-1.5" aria-hidden="true">·</span>
              {changedCount} {changedCount === 1 ? "difference" : "differences"} from {sourceFileName}
            </p>
          </div>
        </div>
        <button
          type="button"
          onClick={onCancel}
          title="Close this comparison panel without changing your Master Sheet row"
          aria-label="Close comparison"
          className="p-1 text-[#64748B] hover:text-[#0F172A]"
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      {/* Quick Selection Bar */}
      <div className="px-5 py-2.5 border-b border-[#ECEFF4] flex flex-wrap items-center justify-between gap-3 text-xs">
        <div className="flex flex-wrap items-center gap-3 text-[#475569]">
          <button
            type="button"
            onClick={selectAllChanges}
            title="Check every field where the PDF differs from the existing Master Sheet row"
            className="text-[#0C6B41] font-medium hover:underline"
          >
            Select all changes
          </button>
          <span aria-hidden="true" className="text-[#CBD5E1]">·</span>
          <button
            type="button"
            onClick={selectBlanksOnly}
            title="Check only empty cells in your existing row so previously entered values stay protected"
            className="text-[#334155] font-medium hover:underline"
          >
            Fill blanks only
          </button>
          <span aria-hidden="true" className="text-[#CBD5E1]">·</span>
          <button
            type="button"
            onClick={selectNone}
            title="Uncheck all fields so you can hand-pick individual updates"
            className="text-[#64748B] hover:underline"
          >
            None
          </button>
        </div>

        <label className="inline-flex items-center gap-2 text-[#475569] cursor-pointer select-none">
          <input
            type="checkbox"
            checked={showUnchanged}
            onChange={(e) => setShowUnchanged(e.target.checked)}
            className="w-3.5 h-3.5 accent-[#0C6B41]"
          />
          <span>Show unchanged ({diffs.length - changedCount})</span>
        </label>
      </div>

      {/* Diff Table */}
      <div className="max-h-[340px] overflow-auto">
        {visibleDiffs.length === 0 ? (
          <p className="px-5 py-8 text-sm text-[#64748B] text-center">
            All extracted fields match the existing row in your Master Sheet.
          </p>
        ) : (
          <table className="w-full border-collapse text-xs">
            <thead>
              <tr className="bg-[#FAFBFD] border-b border-[#ECEFF4] text-[#64748B] sticky top-0">
                <th className="w-10 px-4 py-2 text-center">Use</th>
                <th className="px-3 py-2 text-left font-medium w-44">Field</th>
                <th className="px-3 py-2 text-left font-medium">Current in sheet</th>
                <th className="px-3 py-2 text-left font-medium">New from PDF</th>
                <th className="px-4 py-2 text-right font-medium w-28">Change</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#F1F5F9]">
              {visibleDiffs.map((diff) => {
                const isSame = diff.status === "same";
                const checked = selectedKeys.has(diff.key);
                const statusText =
                  diff.status === "new"
                    ? "New value"
                    : diff.status === "changed"
                    ? "Changed"
                    : diff.status === "blank-incoming"
                    ? "Blank in PDF"
                    : "Same";

                return (
                  <tr
                    key={diff.key}
                    onClick={() => !isSame && toggleKey(diff.key)}
                    className={`${
                      isSame
                        ? "opacity-60"
                        : checked
                        ? "bg-[#F0F9F4] cursor-pointer"
                        : "hover:bg-[#F8FAFC] cursor-pointer"
                    }`}
                  >
                    <td className="px-4 py-2 text-center">
                      <input
                        type="checkbox"
                        checked={checked}
                        disabled={isSame}
                        onChange={() => toggleKey(diff.key)}
                        onClick={(e) => e.stopPropagation()}
                        className="w-3.5 h-3.5 accent-[#0C6B41]"
                      />
                    </td>
                    <td className="px-3 py-2 font-medium text-[#0F172A]">
                      {diff.label}
                    </td>
                    <td
                      dir="auto"
                      className={`px-3 py-2 font-mono break-words max-w-[240px] ${
                        checked && diff.existingValue
                          ? "text-[#94A3B8] line-through"
                          : "text-[#475569]"
                      }`}
                    >
                      {diff.existingValue || "—"}
                    </td>
                    <td
                      dir="auto"
                      className={`px-3 py-2 font-mono break-words max-w-[240px] ${
                        checked && !isSame
                          ? "text-[#0C6B41] font-medium"
                          : "text-[#0F172A]"
                      }`}
                    >
                      {diff.incomingValue || "—"}
                    </td>
                    <td
                      className={`px-4 py-2 text-right whitespace-nowrap ${
                        diff.status === "new"
                          ? "text-[#0C6B41]"
                          : diff.status === "changed"
                          ? "text-[#B45309]"
                          : "text-[#64748B]"
                      }`}
                    >
                      {statusText}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </div>

      {/* Footer Actions */}
      <div className="px-5 py-3 border-t border-[#E2E8F0] bg-[#FAFBFD] flex flex-wrap items-center justify-between gap-3">
        <span className="text-xs text-[#64748B] tabular-nums">
          {selectedKeys.size} {selectedKeys.size === 1 ? "field" : "fields"} selected to update
        </span>
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={onAddAsNewRow}
            title="Add this PDF as a brand-new row in your Master Sheet instead of modifying the existing row"
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-[#334155] bg-white border border-[#CBD5E1] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap"
          >
            <Plus className="w-3.5 h-3.5" aria-hidden="true" />
            Save as new row
          </button>
          <button
            type="button"
            onClick={() => onApplyUpdate(Array.from(selectedKeys))}
            disabled={selectedKeys.size === 0}
            title="Write only the checked fields into the existing matched Master Sheet row"
            className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-medium text-white bg-[#0C6B41] rounded-md hover:bg-[#095534] transition-colors whitespace-nowrap disabled:opacity-40"
          >
            <Check className="w-3.5 h-3.5" aria-hidden="true" />
            Update selected fields
          </button>
        </div>
      </div>
    </div>
  );
};
