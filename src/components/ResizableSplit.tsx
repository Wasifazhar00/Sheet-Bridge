import React, { useCallback, useEffect, useRef, useState } from "react";
import { Lock, PanelLeftClose, PanelLeftOpen, RotateCcw, Unlock } from "lucide-react";

export interface PanelLayoutPrefs {
  leftPct: number;
  panelHeight: number;
  locked: boolean;
}

function readStoredLayout(storageKey: string, defaults: PanelLayoutPrefs): PanelLayoutPrefs {
  try {
    const raw = localStorage.getItem(storageKey);
    if (!raw) return defaults;
    const parsed = JSON.parse(raw) as Partial<PanelLayoutPrefs>;
    const leftPct =
      typeof parsed.leftPct === "number" && Number.isFinite(parsed.leftPct)
        ? Math.max(20, Math.min(72, parsed.leftPct))
        : defaults.leftPct;
    const panelHeight =
      typeof parsed.panelHeight === "number" && Number.isFinite(parsed.panelHeight)
        ? Math.max(420, Math.min(1400, parsed.panelHeight))
        : defaults.panelHeight;
    const locked = typeof parsed.locked === "boolean" ? parsed.locked : defaults.locked;
    return { leftPct, panelHeight, locked };
  } catch {
    return defaults;
  }
}

export function usePanelLayout(storageKey: string, defaults: PanelLayoutPrefs) {
  const [layout, setLayout] = useState<PanelLayoutPrefs>(() =>
    readStoredLayout(storageKey, defaults)
  );
  const [isDesktop, setIsDesktop] = useState<boolean>(() =>
    typeof window !== "undefined" ? window.innerWidth >= 1024 : true
  );

  useEffect(() => {
    const mq = window.matchMedia("(min-width: 1024px)");
    const onChange = () => setIsDesktop(mq.matches);
    onChange();
    mq.addEventListener("change", onChange);
    return () => mq.removeEventListener("change", onChange);
  }, []);

  useEffect(() => {
    try {
      localStorage.setItem(storageKey, JSON.stringify(layout));
    } catch {
      // Ignore storage quota errors for UI prefs
    }
  }, [storageKey, layout]);

  const setLeftPct = useCallback((pct: number) => {
    const clamped = Math.max(20, Math.min(72, Math.round(pct * 10) / 10));
    setLayout((prev) => (prev.locked ? prev : { ...prev, leftPct: clamped }));
  }, []);

  const setPanelHeight = useCallback((height: number) => {
    const clamped = Math.max(420, Math.min(1400, Math.round(height)));
    setLayout((prev) => (prev.locked ? prev : { ...prev, panelHeight: clamped }));
  }, []);

  const toggleLock = useCallback(() => {
    setLayout((prev) => ({ ...prev, locked: !prev.locked }));
  }, []);

  const resetLayout = useCallback(() => {
    setLayout(defaults);
  }, [defaults.leftPct, defaults.panelHeight, defaults.locked]);

  return {
    layout,
    isDesktop,
    setLeftPct,
    setPanelHeight,
    toggleLock,
    resetLayout,
  };
}

interface LayoutLockControlsProps {
  locked: boolean;
  onToggleLock: () => void;
  onReset: () => void;
  leftPct: number;
  panelHeight?: number;
  leftCollapsed?: boolean;
  onToggleLeftCollapsed?: () => void;
  collapseLabel?: string;
}

export const LayoutLockControls: React.FC<LayoutLockControlsProps> = ({
  locked,
  onToggleLock,
  onReset,
  leftPct,
  panelHeight,
  leftCollapsed = false,
  onToggleLeftCollapsed,
  collapseLabel = "left panel",
}) => (
  <div className="inline-flex items-center gap-1 text-[11px] shrink-0">
    {onToggleLeftCollapsed && (
      <button
        type="button"
        onClick={onToggleLeftCollapsed}
        aria-pressed={leftCollapsed}
        title={
          leftCollapsed
            ? `Show ${collapseLabel} side-by-side`
            : `Hide ${collapseLabel} for full-width view`
        }
        className={`hidden lg:inline-flex items-center gap-1 px-2 py-1 rounded-md border font-medium transition-colors whitespace-nowrap ${
          leftCollapsed
            ? "bg-[#EFF7F3] border-[#CBE7D8] text-[#0C6B41]"
            : "bg-white border-[#CBD5E1] text-[#334155] hover:bg-[#F8FAFC]"
        }`}
      >
        {leftCollapsed ? (
          <PanelLeftOpen className="w-3 h-3" aria-hidden="true" />
        ) : (
          <PanelLeftClose className="w-3 h-3" aria-hidden="true" />
        )}
        <span>{leftCollapsed ? `Show panel` : `Full width`}</span>
      </button>
    )}
    <button
      type="button"
      onClick={onToggleLock}
      aria-pressed={locked}
      title={
        locked
          ? "Layout locked so borders won't resize by mistake. Click to unlock and drag section borders."
          : "Drag the vertical divider or bottom border to resize panels. Click to lock layout."
      }
      className={`inline-flex items-center gap-1 px-2 py-1 rounded-md border font-medium transition-colors whitespace-nowrap ${
        locked
          ? "bg-[#EFF7F3] border-[#CBE7D8] text-[#0C6B41]"
          : "bg-white border-[#CBD5E1] text-[#334155] hover:bg-[#F8FAFC]"
      }`}
    >
      {locked ? (
        <Lock className="w-3 h-3" aria-hidden="true" />
      ) : (
        <Unlock className="w-3 h-3" aria-hidden="true" />
      )}
      <span>{locked ? "Locked" : "Resize On"}</span>
    </button>
    <button
      type="button"
      onClick={onReset}
      disabled={locked}
      title={`Reset panel proportions (currently ${Math.round(leftPct)}% / ${Math.round(100 - leftPct)}%${panelHeight ? `, ${panelHeight}px tall` : ""})`}
      className="inline-flex items-center gap-1 px-1.5 py-1 rounded-md border border-[#E2E8F0] bg-white text-[#64748B] hover:text-[#0F172A] hover:bg-[#F8FAFC] disabled:opacity-40 transition-colors"
      aria-label="Reset panel layout"
    >
      <RotateCcw className="w-3 h-3" aria-hidden="true" />
    </button>
  </div>
);

interface SplitResizeHandleProps {
  containerRef: React.RefObject<HTMLDivElement | null>;
  locked: boolean;
  onResizePct: (pct: number) => void;
  minPct?: number;
  maxPct?: number;
  orientation?: "vertical" | "horizontal";
}

/**
 * Draggable border splitter between left and right workspace panes.
 * Automatically disabled when layout is locked so accidental drags do nothing.
 */
export const VerticalSplitHandle: React.FC<SplitResizeHandleProps> = ({
  containerRef,
  locked,
  onResizePct,
  minPct = 20,
  maxPct = 72,
}) => {
  const [dragging, setDragging] = useState(false);

  const onPointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    if (locked) return;
    const container = containerRef.current;
    if (!container) return;
    e.preventDefault();
    const target = e.currentTarget;
    target.setPointerCapture(e.pointerId);
    setDragging(true);

    const update = (clientX: number) => {
      const rect = container.getBoundingClientRect();
      if (rect.width <= 0) return;
      const pct = ((clientX - rect.left) / rect.width) * 100;
      onResizePct(Math.max(minPct, Math.min(maxPct, pct)));
    };

    const onMove = (ev: PointerEvent) => update(ev.clientX);
    const onUp = () => {
      setDragging(false);
      target.removeEventListener("pointermove", onMove);
      target.removeEventListener("pointerup", onUp);
      target.removeEventListener("pointercancel", onUp);
    };

    target.addEventListener("pointermove", onMove);
    target.addEventListener("pointerup", onUp);
    target.addEventListener("pointercancel", onUp);
  };

  return (
    <div
      role="separator"
      aria-orientation="vertical"
      aria-label="Resize left and right panels"
      onPointerDown={onPointerDown}
      title={
        locked
          ? "Layout is locked — click Locked to unlock border resizing"
          : "Drag left or right to resize Form Pairs and Extracted Fields panels"
      }
      className={`hidden lg:flex items-center justify-center w-2.5 -mx-0.5 shrink-0 select-none touch-none transition-colors ${
        locked
          ? "cursor-default"
          : "cursor-col-resize group"
      }`}
    >
      <div
        className={`w-[3px] h-16 rounded-full transition-colors ${
          locked
            ? "bg-transparent"
            : dragging
            ? "bg-[#0C6B41] h-28"
            : "bg-[#CBD5E1] group-hover:bg-[#0C6B41] group-hover:h-24"
        }`}
      />
    </div>
  );
};

interface BottomResizeHandleProps {
  currentHeight: number;
  locked: boolean;
  onResizeHeight: (height: number) => void;
  minHeight?: number;
  maxHeight?: number;
}

/**
 * Draggable bottom border handle to increase or decrease section height freely.
 */
export const BottomResizeHandle: React.FC<BottomResizeHandleProps> = ({
  currentHeight,
  locked,
  onResizeHeight,
  minHeight = 420,
  maxHeight = 1400,
}) => {
  const [dragging, setDragging] = useState(false);
  const startYRef = useRef(0);
  const startHeightRef = useRef(currentHeight);

  const onPointerDown = (e: React.PointerEvent<HTMLDivElement>) => {
    if (locked) return;
    e.preventDefault();
    const target = e.currentTarget;
    target.setPointerCapture(e.pointerId);
    startYRef.current = e.clientY;
    startHeightRef.current = currentHeight;
    setDragging(true);

    const onMove = (ev: PointerEvent) => {
      const next = startHeightRef.current + (ev.clientY - startYRef.current);
      onResizeHeight(Math.max(minHeight, Math.min(maxHeight, next)));
    };

    const onUp = () => {
      setDragging(false);
      target.removeEventListener("pointermove", onMove);
      target.removeEventListener("pointerup", onUp);
      target.removeEventListener("pointercancel", onUp);
    };

    target.addEventListener("pointermove", onMove);
    target.addEventListener("pointerup", onUp);
    target.addEventListener("pointercancel", onUp);
  };

  if (locked) return null;

  return (
    <div
      role="separator"
      aria-orientation="horizontal"
      aria-label="Resize workspace height"
      onPointerDown={onPointerDown}
      title="Drag up or down to increase or decrease workspace height"
      className="hidden lg:flex items-center justify-center h-3 mt-0.5 cursor-row-resize select-none touch-none group"
    >
      <div
        className={`h-[3px] w-20 rounded-full transition-colors ${
          dragging ? "bg-[#0C6B41] w-32" : "bg-[#CBD5E1] group-hover:bg-[#0C6B41] group-hover:w-28"
        }`}
      />
    </div>
  );
};
