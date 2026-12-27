import React, { useEffect, useMemo, useRef, useState } from "react";
import { CornerDownLeft, Search, X } from "lucide-react";

export interface CommandPaletteAction {
  id: string;
  label: string;
  group: string;
  description?: string;
  shortcut?: string;
  icon: React.ComponentType<{ className?: string }>;
  disabled?: boolean;
  onSelect: () => void;
}

interface CommandPaletteProps {
  open: boolean;
  onClose: () => void;
  actions: CommandPaletteAction[];
}

export const CommandPalette: React.FC<CommandPaletteProps> = ({
  open,
  onClose,
  actions,
}) => {
  const [query, setQuery] = useState("");
  const [activeIndex, setActiveIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    const list = actions.filter((a) => {
      if (a.disabled) return false;
      if (!q) return true;
      return (
        a.label.toLowerCase().includes(q) ||
        a.group.toLowerCase().includes(q) ||
        (a.description || "").toLowerCase().includes(q)
      );
    });
    return list;
  }, [actions, query]);

  useEffect(() => {
    if (!open) return;
    setQuery("");
    setActiveIndex(0);
    const id = window.setTimeout(() => inputRef.current?.focus(), 20);
    return () => window.clearTimeout(id);
  }, [open]);

  useEffect(() => {
    if (activeIndex >= filtered.length) {
      setActiveIndex(Math.max(0, filtered.length - 1));
    }
  }, [filtered.length, activeIndex]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === "Escape") {
        e.preventDefault();
        onClose();
        return;
      }
      if (e.key === "ArrowDown") {
        e.preventDefault();
        setActiveIndex((idx) => (filtered.length ? (idx + 1) % filtered.length : 0));
        return;
      }
      if (e.key === "ArrowUp") {
        e.preventDefault();
        setActiveIndex((idx) =>
          filtered.length ? (idx - 1 + filtered.length) % filtered.length : 0
        );
        return;
      }
      if (e.key === "Enter" && filtered[activeIndex]) {
        e.preventDefault();
        const chosen = filtered[activeIndex];
        onClose();
        chosen.onSelect();
      }
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [open, filtered, activeIndex, onClose]);

  if (!open) return null;

  const grouped: { group: string; items: { action: CommandPaletteAction; flatIndex: number }[] }[] = [];
  filtered.forEach((action, flatIndex) => {
    const existing = grouped.find((g) => g.group === action.group);
    if (existing) existing.items.push({ action, flatIndex });
    else grouped.push({ group: action.group, items: [{ action, flatIndex }] });
  });

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/35 backdrop-blur-[2px] flex items-start justify-center pt-[12vh] px-4 animate-fade-in"
      onClick={onClose}
      role="dialog"
      aria-modal="true"
      aria-label="Quick Jump and Actions"
    >
      <div
        className="w-full max-w-xl bg-white border border-[#D5DCE6] rounded-xl shadow-2xl overflow-hidden animate-palette-in"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-4 py-3 border-b border-[#E8EDF3] flex items-center gap-2.5">
          <Search className="w-4 h-4 text-[#64748B] shrink-0" aria-hidden="true" />
          <input
            ref={inputRef}
            type="text"
            value={query}
            onChange={(e) => {
              setQuery(e.target.value);
              setActiveIndex(0);
            }}
            placeholder="Jump to a screen or run an action..."
            className="flex-1 min-w-0 text-sm text-[#0F172A] placeholder:text-[#94A3B8] bg-transparent border-0 focus:outline-none"
          />
          <button
            type="button"
            onClick={onClose}
            title="Close Quick Jump (Esc)"
            aria-label="Close Quick Jump"
            className="p-1 text-[#94A3B8] hover:text-[#0F172A] rounded-md hover:bg-[#F1F5F9]"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        <div className="max-h-[380px] overflow-y-auto py-2">
          {grouped.length === 0 ? (
            <p className="px-4 py-10 text-center text-xs text-[#64748B]">
              No matching screens or actions for &ldquo;{query}&rdquo;.
            </p>
          ) : (
            grouped.map((g) => (
              <div key={g.group} className="mb-1.5 last:mb-0">
                <p className="px-4 py-1 text-[10.5px] font-semibold text-[#94A3B8]">
                  {g.group}
                </p>
                {g.items.map(({ action, flatIndex }) => {
                  const Icon = action.icon;
                  const active = flatIndex === activeIndex;
                  return (
                    <button
                      key={action.id}
                      type="button"
                      onMouseEnter={() => setActiveIndex(flatIndex)}
                      onClick={() => {
                        onClose();
                        action.onSelect();
                      }}
                      title={action.description || action.label}
                      className={`w-full px-4 py-2 flex items-center justify-between gap-3 text-left transition-colors ${
                        active ? "bg-[#ECF7F1] text-[#0A5F39]" : "text-[#0F172A] hover:bg-[#F8FAFC]"
                      }`}
                    >
                      <span className="flex items-center gap-3 min-w-0">
                        <span
                          className={`w-7 h-7 rounded-lg flex items-center justify-center shrink-0 border ${
                            active
                              ? "bg-white border-[#B6DEC9] text-[#0C6B41]"
                              : "bg-[#F8FAFC] border-[#E2E8F0] text-[#64748B]"
                          }`}
                        >
                          <Icon className="w-3.5 h-3.5" aria-hidden="true" />
                        </span>
                        <span className="min-w-0">
                          <span className="block text-[13px] font-medium truncate">
                            {action.label}
                          </span>
                          {action.description && (
                            <span className="block text-[11px] text-[#64748B] truncate">
                              {action.description}
                            </span>
                          )}
                        </span>
                      </span>
                      <span className="flex items-center gap-1.5 shrink-0">
                        {action.shortcut && <span className="sb-kbd">{action.shortcut}</span>}
                        {active && (
                          <CornerDownLeft className="w-3.5 h-3.5 text-[#0C6B41]" aria-hidden="true" />
                        )}
                      </span>
                    </button>
                  );
                })}
              </div>
            ))
          )}
        </div>

        <div className="px-4 py-2 border-t border-[#E8EDF3] bg-[#F8FAFC] flex items-center justify-between text-[11px] text-[#64748B]">
          <span className="flex items-center gap-2">
            <span className="sb-kbd">↑</span>
            <span className="sb-kbd">↓</span>
            <span>Navigate</span>
            <span className="text-[#CBD5E1]" aria-hidden="true">·</span>
            <span className="sb-kbd">Enter</span>
            <span>Run</span>
          </span>
          <span className="flex items-center gap-1.5">
            <span className="sb-kbd">Esc</span>
            <span>Close</span>
          </span>
        </div>
      </div>
    </div>
  );
};
