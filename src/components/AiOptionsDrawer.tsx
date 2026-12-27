import React, { useEffect, useMemo, useState } from "react";
import {
  BookOpen,
  Plus,
  Search,
  Sparkles,
  Trash2,
  X,
} from "lucide-react";
import type {
  AiMiniToolsConfig,
  CustomSynonymEntry,
  FieldRule,
} from "../types";
import {
  getSemanticBrainStatus,
  testPhraseAgainstFields,
} from "../utils/semanticBrain";

interface AiOptionsDrawerProps {
  open: boolean;
  onClose: () => void;
  aiConfig: AiMiniToolsConfig;
  onChangeAiConfig: (next: AiMiniToolsConfig) => void;
  fields: FieldRule[];
  customSynonyms: CustomSynonymEntry[];
  onAddCustomSynonym: (phrase: string, targetKey: string, targetLabel: string) => void;
  onDeleteCustomSynonym: (id: string) => void;
  activeWorkbookName?: string | null;
}

const ORIGIN_LABELS: Record<CustomSynonymEntry["origin"], string> = {
  "single-edit": "Single edit",
  "reverse-value": "Reverse PDF scan",
  "excel-header": "Excel header",
  manual: "Manual",
};

export const AiOptionsDrawer: React.FC<AiOptionsDrawerProps> = ({
  open,
  onClose,
  aiConfig,
  onChangeAiConfig,
  fields,
  customSynonyms,
  onAddCustomSynonym,
  onDeleteCustomSynonym,
  activeWorkbookName,
}) => {
  const [testPhrase, setTestPhrase] = useState("");
  const [newPhrase, setNewPhrase] = useState("");
  const [newTargetKey, setNewTargetKey] = useState<string>(fields[0]?.key || "");
  const [filterText, setFilterText] = useState("");

  const packStatus = getSemanticBrainStatus();

  const effectiveTargetKey = useMemo(() => {
    if (fields.some((f) => f.key === newTargetKey)) return newTargetKey;
    return fields[0]?.key || "";
  }, [fields, newTargetKey]);

  const sandboxHits = useMemo(
    () =>
      testPhraseAgainstFields(
        testPhrase,
        fields,
        customSynonyms,
        aiConfig.matchingMode
      ),
    [testPhrase, fields, customSynonyms, aiConfig.matchingMode]
  );

  const visibleSynonyms = useMemo(() => {
    const q = filterText.trim().toLowerCase();
    if (!q) return customSynonyms;
    return customSynonyms.filter(
      (s) =>
        s.phrase.toLowerCase().includes(q) ||
        s.targetLabel.toLowerCase().includes(q) ||
        s.targetKey.toLowerCase().includes(q)
    );
  }, [customSynonyms, filterText]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [open, onClose]);

  if (!open) return null;

  const handleAdd = (e: React.FormEvent) => {
    e.preventDefault();
    const clean = newPhrase.trim();
    if (!clean || !effectiveTargetKey) return;
    const targetField = fields.find((f) => f.key === effectiveTargetKey);
    onAddCustomSynonym(clean, effectiveTargetKey, targetField?.label || effectiveTargetKey);
    setNewPhrase("");
  };

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/35 flex items-center justify-center p-4"
      role="dialog"
      aria-modal="true"
      aria-label="AI Mini Tools & Synonym Memory"
      onClick={onClose}
    >
      <div
        className="bg-white border border-[#E2E8F0] rounded-lg w-full max-w-3xl max-h-[88vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="px-5 py-3.5 border-b border-[#ECEFF4] flex items-center justify-between gap-3">
          <div className="min-w-0">
            <div className="flex items-center gap-2">
              <Sparkles className="w-4 h-4 text-[#0C6B41] shrink-0" aria-hidden="true" />
              <h2 className="text-sm font-semibold text-[#0F172A]">
                Offline AI Mini Tools &amp; Synonym Memory
              </h2>
            </div>
            <p className="text-xs text-[#64748B] mt-0.5 tabular-nums truncate">
              {packStatus.loaded
                ? `Semantic Pack loaded (${(packStatus.sizeBytes / (1024 * 1024)).toFixed(2)} MB · ${packStatus.vocabCount.toLocaleString()} vocab terms · ${packStatus.gazetteerCount} gazetteer entries)`
                : "Offline core active"}
              {activeWorkbookName ? ` · Synced with ${activeWorkbookName}` : ""}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            title="Close the Offline AI Mini Tools drawer (all changes are already saved locally)"
            aria-label="Close AI options"
            className="p-1.5 text-[#64748B] hover:text-[#0F172A] rounded-md"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto divide-y divide-[#ECEFF4]">
          {/* Section 1: Automation Toggles & Strictness */}
          <div className="px-5 py-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div>
                <h3 className="text-xs font-semibold text-[#0F172A]">
                  Automation &amp; Matching Sensitivity
                </h3>
                <p className="text-[11px] text-[#64748B]">
                  Controls how sheet columns, synonyms, OCR repairs, and single edits behave offline
                </p>
              </div>

              <div className="flex items-center gap-1 p-1 bg-[#F1F5F9] rounded-md shrink-0">
                {(["strict", "balanced", "broad"] as const).map((mode) => (
                  <button
                    key={mode}
                    type="button"
                    onClick={() => onChangeAiConfig({ ...aiConfig, matchingMode: mode })}
                    title={
                      mode === "strict"
                        ? "Strict mode: matches only exact or near-exact labels to minimize any chance of false matches"
                        : mode === "balanced"
                        ? "Balanced mode: recommended mix of accuracy and abbreviation/Urdu recognition"
                        : "Broad mode: catches looser wording and partial phrases on messy or unusual PDF forms"
                    }
                    className={`px-2.5 py-1 text-[11px] font-medium rounded capitalize transition-colors whitespace-nowrap shrink-0 ${
                      aiConfig.matchingMode === mode
                        ? "bg-white text-[#0F172A] shadow-sm"
                        : "text-[#475569] hover:text-[#0F172A]"
                    }`}
                  >
                    {mode}
                  </button>
                ))}
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 text-xs text-[#334155]">
              <label className="flex items-start gap-2.5 p-2.5 border border-[#E2E8F0] rounded-md cursor-pointer hover:bg-[#FAFBFD]">
                <input
                  type="checkbox"
                  checked={aiConfig.autoMatchOnDrop}
                  onChange={(e) =>
                    onChangeAiConfig({ ...aiConfig, autoMatchOnDrop: e.target.checked })
                  }
                  className="mt-0.5 w-3.5 h-3.5 accent-[#0C6B41]"
                />
                <span>
                  <span className="font-medium text-[#0F172A] block">
                    Auto-match on PDF drop
                  </span>
                  <span className="text-[11px] text-[#64748B]">
                    Run semantic Excel &amp; synonym matching automatically on every PDF
                  </span>
                </span>
              </label>

              <label className="flex items-start gap-2.5 p-2.5 border border-[#E2E8F0] rounded-md cursor-pointer hover:bg-[#FAFBFD]">
                <input
                  type="checkbox"
                  checked={aiConfig.autoLearnSingleEdit}
                  onChange={(e) =>
                    onChangeAiConfig({ ...aiConfig, autoLearnSingleEdit: e.target.checked })
                  }
                  className="mt-0.5 w-3.5 h-3.5 accent-[#0C6B41]"
                />
                <span>
                  <span className="font-medium text-[#0F172A] block">
                    Learn from single edits
                  </span>
                  <span className="text-[11px] text-[#64748B]">
                    Remember custom wording immediately after 1 manual pick or typed fix
                  </span>
                </span>
              </label>

              <label className="flex items-start gap-2.5 p-2.5 border border-[#E2E8F0] rounded-md cursor-pointer hover:bg-[#FAFBFD]">
                <input
                  type="checkbox"
                  checked={aiConfig.ocrDigitRepair}
                  onChange={(e) =>
                    onChangeAiConfig({ ...aiConfig, ocrDigitRepair: e.target.checked })
                  }
                  className="mt-0.5 w-3.5 h-3.5 accent-[#0C6B41]"
                />
                <span>
                  <span className="font-medium text-[#0F172A] block">
                    OCR digit &amp; CNIC format repair
                  </span>
                  <span className="text-[11px] text-[#64748B]">
                    Suggest fixes for O/0 or I/1 swaps in IDs, IBANs, dates &amp; spacing
                  </span>
                </span>
              </label>

              <label className="flex items-start gap-2.5 p-2.5 border border-[#E2E8F0] rounded-md cursor-pointer hover:bg-[#FAFBFD]">
                <input
                  type="checkbox"
                  checked={aiConfig.valueContextRescue}
                  onChange={(e) =>
                    onChangeAiConfig({ ...aiConfig, valueContextRescue: e.target.checked })
                  }
                  className="mt-0.5 w-3.5 h-3.5 accent-[#0C6B41]"
                />
                <span>
                  <span className="font-medium text-[#0F172A] block">
                    Value-context rescue hints
                  </span>
                  <span className="text-[11px] text-[#64748B]">
                    Propose clickable preview candidates for unmapped lines without guessing blanks
                  </span>
                </span>
              </label>
            </div>
          </div>

          {/* Section 2: Interactive Synonym Tester Sandbox */}
          <div className="px-5 py-4 space-y-2.5 bg-[#FAFBFD]">
            <div>
              <h3 className="text-xs font-semibold text-[#0F172A]">
                Test Any Wording or Acronym (Interactive Sandbox)
              </h3>
              <p className="text-[11px] text-[#64748B]">
                Type any PDF label such as &quot;Computerized National Identity Card&quot;, &quot;Shanakhti Card&quot;, or &quot;S/O&quot; to preview how the AI maps it
              </p>
            </div>
            <div className="relative">
              <Search
                className="w-3.5 h-3.5 text-[#64748B] absolute left-3 top-1/2 -translate-y-1/2"
                aria-hidden="true"
              />
              <input
                type="text"
                dir="auto"
                value={testPhrase}
                onChange={(e) => setTestPhrase(e.target.value)}
                placeholder="Type any label phrase to test semantic matching..."
                className="w-full pl-8 pr-3 py-2 text-xs bg-white border border-[#CBD5E1] rounded-md focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/30"
              />
            </div>

            {testPhrase.trim() && (
              <div className="bg-white border border-[#E2E8F0] rounded-md divide-y divide-[#F1F5F9]">
                {sandboxHits.length === 0 ? (
                  <p className="px-3 py-2 text-[11px] text-[#64748B]">
                    No field scored high enough in {aiConfig.matchingMode} mode — add it as a custom synonym below to teach it in 1 click.
                  </p>
                ) : (
                  sandboxHits.map((hit) => (
                    <div
                      key={hit.fieldKey}
                      className="px-3 py-2 flex items-center justify-between gap-3 text-xs"
                    >
                      <div className="min-w-0">
                        <span className="font-medium text-[#0F172A]">
                          {hit.fieldLabel}
                        </span>
                        {hit.excelHeader && hit.excelHeader !== hit.fieldLabel && (
                          <span className="ml-1.5 text-[11px] text-[#64748B]">
                            · Excel: {hit.excelHeader}
                          </span>
                        )}
                        <span className="block text-[11px] text-[#64748B] truncate">
                          {hit.reason}
                        </span>
                      </div>
                      <span className="font-mono text-xs font-semibold text-[#0C6B41] tabular-nums shrink-0">
                        {hit.score}%
                      </span>
                    </div>
                  ))
                )}
              </div>
            )}
          </div>

          {/* Section 3: Custom Synonyms Glossary + 1-Click Add */}
          <div className="px-5 py-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-2">
                <BookOpen className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                <h3 className="text-xs font-semibold text-[#0F172A] tabular-nums">
                  Custom Synonym Glossary ({customSynonyms.length})
                </h3>
              </div>
              {customSynonyms.length > 3 && (
                <input
                  type="text"
                  value={filterText}
                  onChange={(e) => setFilterText(e.target.value)}
                  placeholder="Filter synonyms..."
                  className="px-2.5 py-1 text-xs bg-white border border-[#CBD5E1] rounded-md w-48"
                />
              )}
            </div>

            <form onSubmit={handleAdd} className="flex flex-col sm:flex-row gap-2">
              <input
                type="text"
                dir="auto"
                value={newPhrase}
                onChange={(e) => setNewPhrase(e.target.value)}
                placeholder='Custom PDF phrase (e.g. "Citizen ID #" or "cnic")'
                className="flex-1 px-3 py-1.5 text-xs bg-white border border-[#CBD5E1] rounded-md focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/30"
              />
              <select
                value={effectiveTargetKey}
                onChange={(e) => setNewTargetKey(e.target.value)}
                aria-label="Maps to Excel or template field"
                className="sm:w-52 px-2.5 py-1.5 text-xs bg-white border border-[#CBD5E1] rounded-md"
              >
                {fields.map((f) => (
                  <option key={f.key} value={f.key}>
                    {f.label}
                    {f.isExcelDynamic ? " (Excel col)" : ""}
                  </option>
                ))}
              </select>
              <button
                type="submit"
                disabled={!newPhrase.trim() || !effectiveTargetKey}
                title="Save this custom PDF phrase so SheetBridge always maps it to the selected field or Excel column"
                className="inline-flex items-center justify-center gap-1.5 px-3.5 py-1.5 text-xs font-medium text-white bg-[#0C6B41] rounded-md hover:bg-[#095534] whitespace-nowrap shrink-0 disabled:opacity-50"
              >
                <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                Add Synonym
              </button>
            </form>

            {visibleSynonyms.length === 0 ? (
              <p className="text-[11px] text-[#64748B] py-3">
                No custom synonyms saved yet. Any manual correction or PDF pick automatically teaches one here.
              </p>
            ) : (
              <div className="border border-[#E2E8F0] rounded-md overflow-hidden max-h-[210px] overflow-y-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-[#FAFBFD] border-b border-[#ECEFF4] text-[#64748B]">
                    <tr>
                      <th className="px-3 py-2 font-medium">PDF Phrase</th>
                      <th className="px-3 py-2 font-medium">Maps To Field</th>
                      <th className="px-3 py-2 font-medium">Learned Via</th>
                      <th className="w-12 px-2 py-2 text-center font-medium">Del</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#F1F5F9]">
                    {visibleSynonyms.map((syn) => (
                      <tr key={syn.id} className="hover:bg-[#FAFBFD]">
                        <td dir="auto" className="px-3 py-1.5 font-mono text-[#0F172A]">
                          {syn.phrase}
                        </td>
                        <td className="px-3 py-1.5 font-medium text-[#0C6B41]">
                          {syn.targetLabel}
                        </td>
                        <td className="px-3 py-1.5 text-[#64748B] tabular-nums">
                          {ORIGIN_LABELS[syn.origin]} · {syn.useCount}x
                        </td>
                        <td className="px-2 py-1.5 text-center">
                          <button
                            type="button"
                            onClick={() => onDeleteCustomSynonym(syn.id)}
                            title={`Delete the custom synonym "${syn.phrase}" so it is no longer used during matching`}
                            aria-label={`Remove synonym ${syn.phrase}`}
                            className="p-1 text-[#94A3B8] hover:text-[#DC2626]"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </div>

        {/* Footer */}
        <div className="px-5 py-3 border-t border-[#ECEFF4] bg-[#FAFBFD] flex items-center justify-between text-xs text-[#64748B]">
          <span>Changes save locally &amp; apply offline immediately</span>
          <button
            type="button"
            onClick={onClose}
            title="Close this drawer and return to Extract PDF with all updated AI settings applied"
            className="px-4 py-1.5 text-xs font-medium text-white bg-[#0C6B41] rounded-md hover:bg-[#095534] whitespace-nowrap shrink-0"
          >
            Done
          </button>
        </div>
      </div>
    </div>
  );
};
