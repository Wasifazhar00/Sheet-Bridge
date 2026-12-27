import { useEffect, useRef, useState } from "react";

interface TooltipState {
  text: string;
  left: number;
  top: number;
  placement: "top" | "bottom";
}

const HOVER_DELAY_MS = 160;

function computePosition(target: HTMLElement, text: string): TooltipState {
  const rect = target.getBoundingClientRect();
  const estWidth = Math.min(288, Math.max(140, text.length * 6.4));
  const estHeight = Math.ceil(text.length / 40) * 16 + 20;
  const margin = 10;

  let left = rect.left + rect.width / 2;
  const halfW = estWidth / 2;
  if (left - halfW < margin) left = halfW + margin;
  if (left + halfW > window.innerWidth - margin) {
    left = window.innerWidth - halfW - margin;
  }

  const spaceAbove = rect.top;
  const preferTop = spaceAbove > estHeight + 14;
  const top = preferTop ? rect.top - 8 : rect.bottom + 8;

  return {
    text,
    left,
    top,
    placement: preferTop ? "top" : "bottom",
  };
}

/**
 * Global non-clipping hover/focus tooltip layer.
 * Automatically upgrades any button's native `title` attribute into a fast,
 * readable floating explanation card while restoring `title` on pointer exit.
 */
export function HoverTooltip() {
  const [tip, setTip] = useState<TooltipState | null>(null);
  const timerRef = useRef<number | null>(null);
  const activeElRef = useRef<HTMLElement | null>(null);

  useEffect(() => {
    const clearTimer = () => {
      if (timerRef.current !== null) {
        window.clearTimeout(timerRef.current);
        timerRef.current = null;
      }
    };

    const restoreNativeTitle = (el: HTMLElement | null) => {
      if (!el) return;
      const saved = el.getAttribute("data-native-title");
      if (saved !== null) {
        el.setAttribute("title", saved);
        el.removeAttribute("data-native-title");
      }
    };

    const hide = () => {
      clearTimer();
      restoreNativeTitle(activeElRef.current);
      activeElRef.current = null;
      setTip(null);
    };

    const resolveTarget = (raw: EventTarget | null): HTMLElement | null => {
      if (!(raw instanceof Element)) return null;
      const el = raw.closest("button, a[title], [data-tooltip]") as HTMLElement | null;
      if (!el) return null;
      const text =
        el.getAttribute("data-tooltip") ||
        el.getAttribute("title") ||
        el.getAttribute("data-native-title") ||
        "";
      return text.trim() ? el : null;
    };

    const showFor = (el: HTMLElement, immediate = false) => {
      const text = (
        el.getAttribute("data-tooltip") ||
        el.getAttribute("title") ||
        el.getAttribute("data-native-title") ||
        ""
      ).trim();
      if (!text) return;

      if (activeElRef.current && activeElRef.current !== el) {
        restoreNativeTitle(activeElRef.current);
      }
      if (el.hasAttribute("title")) {
        el.setAttribute("data-native-title", el.getAttribute("title") || "");
        el.removeAttribute("title");
      }
      activeElRef.current = el;

      clearTimer();
      const apply = () => setTip(computePosition(el, text));
      if (immediate) {
        apply();
      } else {
        timerRef.current = window.setTimeout(apply, HOVER_DELAY_MS);
      }
    };

    const onPointerOver = (e: PointerEvent) => {
      if (e.pointerType === "touch") return;
      const el = resolveTarget(e.target);
      if (!el) {
        hide();
        return;
      }
      if (el === activeElRef.current) return;
      showFor(el, false);
    };

    const onPointerOut = (e: PointerEvent) => {
      if (!activeElRef.current) return;
      const next = resolveTarget(e.relatedTarget);
      if (next === activeElRef.current) return;
      hide();
    };

    const onFocusIn = (e: FocusEvent) => {
      const el = resolveTarget(e.target);
      if (!el) return;
      showFor(el, false);
    };

    const onFocusOut = () => hide();
    const onPointerDown = () => hide();
    const onScroll = () => hide();
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === "Escape") hide();
    };

    document.addEventListener("pointerover", onPointerOver, true);
    document.addEventListener("pointerout", onPointerOut, true);
    document.addEventListener("focusin", onFocusIn, true);
    document.addEventListener("focusout", onFocusOut, true);
    document.addEventListener("pointerdown", onPointerDown, true);
    document.addEventListener("scroll", onScroll, true);
    document.addEventListener("keydown", onKeyDown, true);

    return () => {
      hide();
      document.removeEventListener("pointerover", onPointerOver, true);
      document.removeEventListener("pointerout", onPointerOut, true);
      document.removeEventListener("focusin", onFocusIn, true);
      document.removeEventListener("focusout", onFocusOut, true);
      document.removeEventListener("pointerdown", onPointerDown, true);
      document.removeEventListener("scroll", onScroll, true);
      document.removeEventListener("keydown", onKeyDown, true);
    };
  }, []);

  if (!tip) return null;

  return (
    <div
      role="tooltip"
      style={
        {
          left: `${tip.left}px`,
          top: `${tip.top}px`,
          "--tip-ty": tip.placement === "top" ? "-100%" : "0%",
          transform:
            tip.placement === "top"
              ? "translate(-50%, -100%)"
              : "translate(-50%, 0%)",
        } as React.CSSProperties
      }
      className="fixed z-[100] pointer-events-none max-w-[292px] px-3 py-2 text-[11px] leading-relaxed font-medium text-white bg-[#0F172A] border border-white/10 rounded-lg shadow-xl whitespace-normal animate-tip-in"
    >
      {tip.text}
    </div>
  );
}
