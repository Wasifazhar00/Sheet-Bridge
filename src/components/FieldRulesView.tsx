import React, { useMemo, useState } from "react";
import { GraduationCap, Plus, RotateCcw, Trash2 } from "lucide-react";
import type {
  AiMiniToolsConfig,
  BrainBlockedMapping,
  CustomSynonymEntry,
  FieldRule,
  FieldType,
  LearnedRule,
  ParsedPdfDocument,
  SheetTemplate,
} from "../types";
import { columnIndexToLetter } from "../utils/excelEngine";
import { extractFieldsFromDocument } from "../utils/extractor";

interface FieldRulesViewProps {
  templates: SheetTemplate[];
  activeTemplate: SheetTemplate;
  onSelectTemplate: (id: string) => void;
  onUpdateTemplate: (tpl: SheetTemplate) => void;
  onCreateTemplate: () => void;
  onDeleteTemplate: (id: string) => void;
  onResetDefaults: () => void;
  currentPdf: ParsedPdfDocument | null;
  learnedRules: LearnedRule[];
  onDeleteLearnedRule: (id: string) => void;
  onClearLearnedRules: () => void;
  customSynonyms?: CustomSynonymEntry[];
  aiConfig?: AiMiniToolsConfig;
  excelSyncedColCount?: number;
  blockedMappings?: BrainBlockedMapping[];
  onDeleteBlockedMapping?: (id: string) => void;
}

const FIELD_TYPES: { value: FieldType; label: string }[] = [
  { value: "text", label: "Text" },
  { value: "number", label: "Number" },
  { value: "currency", label: "Currency" },
  { value: "date", label: "Date" },
  { value: "email", label: "Email" },
  { value: "phone", label: "Phone" },
];

export const FieldRulesView: React.FC<FieldRulesViewProps> = ({
  templates,
  activeTemplate,
  onSelectTemplate,
  onUpdateTemplate,
  onCreateTemplate,
  onDeleteTemplate,
  onResetDefaults,
  currentPdf,
  learnedRules,
  onDeleteLearnedRule,
  onClearLearnedRules,
  customSynonyms = [],
  aiConfig,
  excelSyncedColCount = 0,
  blockedMappings = [],
  onDeleteBlockedMapping,
}) => {
  const [tab, setTab] = useState<"rules" | "learned">("rules");

  const livePreview = useMemo(() => {
    if (!currentPdf) return null;
    const res = extractFieldsFromDocument(
      currentPdf,
      activeTemplate,
      learnedRules,
      customSynonyms,
      aiConfig
    );
    const map: Record<string, string> = {};
    for (const f of res.fields) {
      map[f.fieldId] = f.value;
    }
    return map;
  }, [currentPdf, activeTemplate, learnedRules, customSynonyms, aiConfig]);

  const templateLearned = useMemo(
    () => learnedRules.filter((r) => r.templateId === activeTemplate.id),
    [learnedRules, activeTemplate.id]
  );

  const updateField = (fieldId: string, patch: Partial<FieldRule>) => {
    const nextFields = activeTemplate.fields.map((f) =>
      f.id === fieldId ? { ...f, ...patch } : f
    );
    onUpdateTemplate({ ...activeTemplate, fields: nextFields });
  };

  const addField = () => {
    const idx = activeTemplate.fields.length + 1;
    const newField: FieldRule = {
      id: `fld-${Date.now()}`,
      key: `field_${idx}`,
      label: `Field ${idx}`,
      type: "text",
      required: false,
      anchors: [],
      regex: "",
    };
    onUpdateTemplate({
      ...activeTemplate,
      fields: [...activeTemplate.fields, newField],
    });
  };

  const removeField = (fieldId: string) => {
    if (activeTemplate.fields.length <= 1) return;
    onUpdateTemplate({
      ...activeTemplate,
      fields: activeTemplate.fields.filter((f) => f.id !== fieldId),
    });
  };

  return (
    <div className="space-y-5">
      {/* Header Toolbar */}
      <div className="bg-white border border-[#E2E8F0] rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-3">
          <div className="flex items-center gap-1 p-1 bg-[#F1F5F9] rounded-md shrink-0">
            <button
              type="button"
              onClick={() => setTab("rules")}
              title="Edit field names, data types, PDF keyword anchors, and optional regex patterns for this template"
              className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                tab === "rules"
                  ? "bg-white text-[#0F172A] shadow-sm"
                  : "text-[#475569] hover:text-[#0F172A]"
              }`}
            >
              Column Rules ({activeTemplate.fields.length})
            </button>
            <button
              type="button"
              onClick={() => setTab("learned")}
              title="Review or forget PDF label rules you taught and Excel header mappings blocked by the Mini Brain"
              className={`px-3 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap ${
                tab === "learned"
                  ? "bg-white text-[#0F172A] shadow-sm"
                  : "text-[#475569] hover:text-[#0F172A]"
              }`}
            >
              Learned Memory ({templateLearned.length})
            </button>
          </div>

          <select
            value={activeTemplate.id}
            onChange={(e) => onSelectTemplate(e.target.value)}
            aria-label="Select template"
            className="px-2.5 py-1.5 text-xs font-medium text-[#0F172A] bg-white border border-[#CBD5E1] rounded-md focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/30"
          >
            {templates.map((t) => (
              <option key={t.id} value={t.id}>
                {t.name}
              </option>
            ))}
          </select>
        </div>

        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={onResetDefaults}
            title="Restore built-in starter templates and field rules back to factory defaults"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#475569] bg-white border border-[#CBD5E1] rounded-md hover:bg-[#F8FAFC] transition-colors whitespace-nowrap"
          >
            <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
            Reset defaults
          </button>
          {templates.length > 1 && (
            <button
              type="button"
              onClick={() => onDeleteTemplate(activeTemplate.id)}
              title={`Delete the currently selected template "${activeTemplate.name}"`}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#DC2626] bg-white border border-[#FECACA] rounded-md hover:bg-[#FEF2F2] transition-colors whitespace-nowrap"
            >
              <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
              Delete
            </button>
          )}
          <button
            type="button"
            onClick={onCreateTemplate}
            title="Create a new blank extraction template for a different bank form or document layout"
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-medium text-white bg-[#0C6B41] rounded-md hover:bg-[#095534] transition-colors whitespace-nowrap"
          >
            <Plus className="w-3.5 h-3.5" aria-hidden="true" />
            New template
          </button>
        </div>
      </div>

      {tab === "learned" ? (
        <div className="space-y-5">
        <div className="bg-white border border-[#E2E8F0] rounded-lg overflow-hidden">
          <div className="px-5 py-3.5 border-b border-[#ECEFF4] flex flex-wrap items-center justify-between gap-3">
            <div>
              <h3 className="text-sm font-semibold text-[#0F172A]">
                Offline learned corrections
              </h3>
              <p className="text-xs text-[#64748B]">
                Rules you taught SheetBridge take top priority over automatic extraction whenever a matching PDF is loaded.
              </p>
            </div>
            {templateLearned.length > 0 && (
              <button
                type="button"
                onClick={onClearLearnedRules}
                title="Delete every learned PDF correction rule saved for this template"
                className="text-xs font-medium text-[#DC2626] hover:underline whitespace-nowrap"
              >
                Forget all
              </button>
            )}
          </div>

          {templateLearned.length === 0 ? (
            <div className="px-6 py-12 text-center">
              <div className="w-10 h-10 mx-auto rounded-md bg-[#F1F5F9] text-[#475569] flex items-center justify-center">
                <GraduationCap className="w-5 h-5" aria-hidden="true" />
              </div>
              <p className="mt-3 text-sm font-medium text-[#0F172A]">
                No corrections taught for {activeTemplate.name} yet
              </p>
              <p className="mt-1 max-w-md mx-auto text-xs text-[#64748B]">
                In <strong>Extract PDF</strong>, click the crosshair button on any field, select the right pair or line from the PDF, and click <strong>Remember</strong>. SheetBridge will apply that mapping automatically next time.
              </p>
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-[#FAFBFD] border-b border-[#E2E8F0] text-[#475569]">
                    <th className="px-4 py-2.5 text-left font-semibold">Sheet Column</th>
                    <th className="px-4 py-2.5 text-left font-semibold">Taught PDF Label</th>
                    <th className="px-4 py-2.5 text-left font-semibold">Section / Pos</th>
                    <th className="px-4 py-2.5 text-left font-semibold">Example Value</th>
                    <th className="w-16 px-3 py-2.5 text-center font-semibold">Forget</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#ECEFF4]">
                  {templateLearned.map((rule) => (
                    <tr key={rule.id} className="hover:bg-[#FAFBFD]">
                      <td className="px-4 py-2.5 font-medium text-[#0F172A]">
                        {rule.fieldLabel}
                      </td>
                      <td dir="auto" className="px-4 py-2.5 font-mono text-[#0C6B41]">
                        {rule.sourceLabel || "(coordinate zone)"}
                        {rule.occurrence && rule.occurrence > 1 ? ` #${rule.occurrence}` : ""}
                      </td>
                      <td className="px-4 py-2.5 text-[#64748B]">
                        {rule.section || "Any"}
                        {rule.page ? ` · p.${rule.page}` : ""}
                      </td>
                      <td dir="auto" className="px-4 py-2.5 font-mono text-[#475569] max-w-[240px] truncate">
                        {rule.sampleValue || "—"}
                      </td>
                      <td className="px-3 py-2.5 text-center">
                        <button
                          type="button"
                          onClick={() => onDeleteLearnedRule(rule.id)}
                          title={`Forget the taught rule linking "${rule.sourceLabel || "coordinate box"}" to "${rule.fieldLabel}"`}
                          aria-label={`Forget rule for ${rule.fieldLabel}`}
                          className="p-1 text-[#94A3B8] hover:text-[#DC2626] transition-colors"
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

        {blockedMappings.length > 0 && (
          <div className="bg-white border border-[#E2E8F0] rounded-lg overflow-hidden">
            <div className="px-5 py-3.5 border-b border-[#ECEFF4]">
              <h3 className="text-sm font-semibold text-[#0F172A]">
                Mini Brain blocked Excel mappings
              </h3>
              <p className="text-xs text-[#64748B]">
                SheetBridge will never fill these Excel columns from the blocked PDF fields.
              </p>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-[#FAFBFD] border-b border-[#E2E8F0] text-[#475569]">
                    <th className="px-4 py-2.5 text-left font-semibold">Excel Header</th>
                    <th className="px-4 py-2.5 text-left font-semibold">Blocked PDF Field</th>
                    <th className="px-4 py-2.5 text-left font-semibold">Reason</th>
                    <th className="w-16 px-3 py-2.5 text-center font-semibold">Remove</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#ECEFF4]">
                  {blockedMappings.map((bm) => (
                    <tr key={bm.id} className="hover:bg-[#FAFBFD]">
                      <td className="px-4 py-2.5 font-medium text-[#0F172A]">
                        {bm.headerLabel}
                      </td>
                      <td className="px-4 py-2.5 font-mono text-[#B91C1C]">
                        {bm.fieldKey}
                      </td>
                      <td className="px-4 py-2.5 text-[#64748B]">
                        {bm.reason}
                      </td>
                      <td className="px-3 py-2.5 text-center">
                        <button
                          type="button"
                          onClick={() => onDeleteBlockedMapping?.(bm.id)}
                          title={`Allow "${bm.headerLabel}" to be matched to "${bm.fieldKey}" again by removing this block rule`}
                          aria-label={`Remove blocked mapping for ${bm.headerLabel}`}
                          className="p-1 text-[#94A3B8] hover:text-[#DC2626] transition-colors"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
        </div>
      ) : (
        <>
          {/* Template Settings */}
          <div className="bg-white border border-[#E2E8F0] rounded-lg p-5 grid grid-cols-1 md:grid-cols-3 gap-4">
            <div>
              <label className="block text-xs font-medium text-[#334155] mb-1">
                Template name
              </label>
              <input
                type="text"
                value={activeTemplate.name}
                onChange={(e) =>
                  onUpdateTemplate({ ...activeTemplate, name: e.target.value })
                }
                className="w-full px-3 py-2 text-xs bg-white border border-[#CBD5E1] rounded-md focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/30"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-[#334155] mb-1">
                Excel sheet tab name
              </label>
              <input
                type="text"
                value={activeTemplate.sheetName}
                maxLength={31}
                onChange={(e) =>
                  onUpdateTemplate({ ...activeTemplate, sheetName: e.target.value })
                }
                className="w-full px-3 py-2 text-xs font-mono bg-white border border-[#CBD5E1] rounded-md focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/30"
              />
            </div>
            <div>
              <label className="block text-xs font-medium text-[#334155] mb-1">
                Auto-detect keywords (comma separated)
              </label>
              <input
                type="text"
                value={activeTemplate.detectKeywords.join(", ")}
                onChange={(e) =>
                  onUpdateTemplate({
                    ...activeTemplate,
                    detectKeywords: e.target.value
                      .split(",")
                      .map((s) => s.trim())
                      .filter(Boolean),
                  })
                }
                placeholder="account opening form, invoice, bill to"
                className="w-full px-3 py-2 text-xs bg-white border border-[#CBD5E1] rounded-md focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/30"
              />
            </div>
          </div>

          {/* Field Rules Table */}
          <div className="bg-white border border-[#E2E8F0] rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-[#ECEFF4] flex items-center justify-between gap-3">
              <div>
                <h3 className="text-sm font-semibold text-[#0F172A]">
                  Column mapping rules
                </h3>
                <p className="text-xs text-[#64748B]">
                  Order: Learned Memory → Offline Semantic AI ({customSynonyms.length} custom synonyms{excelSyncedColCount > 0 ? ` · ${excelSyncedColCount} live Excel columns synced` : ""}) → Regex → Anchor Labels.
                </p>
              </div>
              <button
                type="button"
                onClick={addField}
                title="Add a new column rule to this template so SheetBridge searches for it in PDFs"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-[#0C6B41] bg-[#EDF7F2] rounded-md hover:bg-[#D1FAE5] transition-colors whitespace-nowrap"
              >
                <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                Add column
              </button>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-[#FAFBFD] border-b border-[#E2E8F0] text-[#475569]">
                    <th className="w-12 px-3 py-2.5 text-center font-semibold">Col</th>
                    <th className="px-3 py-2.5 text-left font-semibold min-w-[150px]">
                      Excel Header
                    </th>
                    <th className="px-3 py-2.5 text-left font-semibold w-28">Type</th>
                    <th className="px-3 py-2.5 text-left font-semibold min-w-[220px]">
                      Label Keywords (comma separated)
                    </th>
                    <th className="px-3 py-2.5 text-left font-semibold min-w-[200px]">
                      Optional Regex (group 1)
                    </th>
                    {livePreview && (
                      <th className="px-3 py-2.5 text-left font-semibold min-w-[150px]">
                        Live Match
                      </th>
                    )}
                    <th className="w-12 px-2 py-2.5 text-center font-semibold">Del</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#ECEFF4]">
                  {activeTemplate.fields.map((field, idx) => (
                    <tr key={field.id} className="hover:bg-[#FAFBFD]">
                      <td className="px-3 py-2 text-center font-mono text-[#64748B]">
                        {columnIndexToLetter(idx)}
                      </td>
                      <td className="px-3 py-2">
                        <input
                          type="text"
                          value={field.label}
                          onChange={(e) =>
                            updateField(field.id, { label: e.target.value })
                          }
                          className="w-full px-2 py-1.5 text-xs bg-white border border-[#CBD5E1] rounded focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/30"
                        />
                      </td>
                      <td className="px-3 py-2">
                        <select
                          value={field.type}
                          onChange={(e) =>
                            updateField(field.id, { type: e.target.value as FieldType })
                          }
                          className="w-full px-2 py-1.5 text-xs bg-white border border-[#CBD5E1] rounded focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/30"
                        >
                          {FIELD_TYPES.map((ft) => (
                            <option key={ft.value} value={ft.value}>
                              {ft.label}
                            </option>
                          ))}
                        </select>
                      </td>
                      <td className="px-3 py-2">
                        <input
                          type="text"
                          dir="auto"
                          value={field.anchors.join(", ")}
                          onChange={(e) =>
                            updateField(field.id, {
                              anchors: e.target.value
                                .split(",")
                                .map((s) => s.trim())
                                .filter(Boolean),
                            })
                          }
                          placeholder="invoice no, انوائس نمبر"
                          className="w-full px-2 py-1.5 text-xs bg-white border border-[#CBD5E1] rounded focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/30"
                        />
                      </td>
                      <td className="px-3 py-2">
                        <input
                          type="text"
                          value={field.regex}
                          onChange={(e) =>
                            updateField(field.id, { regex: e.target.value })
                          }
                          placeholder="e.g. INV-(\d+)"
                          className="w-full px-2 py-1.5 text-xs font-mono bg-white border border-[#CBD5E1] rounded focus:outline-none focus:ring-2 focus:ring-[#0C6B41]/30"
                        />
                      </td>
                      {livePreview && (
                        <td dir="auto" className="px-3 py-2 font-mono text-[11px] max-w-[180px] truncate">
                          {livePreview[field.id] ? (
                            <span className="text-[#0C6B41]">{livePreview[field.id]}</span>
                          ) : (
                            <span className="text-[#94A3B8]">—</span>
                          )}
                        </td>
                      )}
                      <td className="px-2 py-2 text-center">
                        <button
                          type="button"
                          onClick={() => removeField(field.id)}
                          disabled={activeTemplate.fields.length <= 1}
                          title={`Remove column rule "${field.label}" from this template`}
                          aria-label={`Remove ${field.label}`}
                          className="p-1 text-[#94A3B8] hover:text-[#DC2626] disabled:opacity-30 transition-colors"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </>
      )}
    </div>
  );
};
