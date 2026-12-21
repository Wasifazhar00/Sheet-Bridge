import React from "react";
import type { ProgressState } from "../types";

interface TaskProgressOverlayProps {
  progress: ProgressState | null;
}

/**
 * Clean determinate Windows-style progress modal showing exact percentages
 * from real PDF page, Excel sheet, column, and ZIP compression callbacks.
 */
export const TaskProgressOverlay: React.FC<TaskProgressOverlayProps> = ({ progress }) => {
  if (!progress || !progress.active) return null;

  const clamped = Math.max(0, Math.min(100, Math.round(progress.percent)));

  return (
    <div
      className="fixed inset-0 z-40 flex items-center justify-center bg-[#0F172A]/20 backdrop-blur-[1px] p-4 animate-fade-in"
      role="status"
      aria-live="polite"
    >
      <div className="w-full max-w-[420px] bg-white border border-[#D4DAE3] rounded-lg px-6 py-5 shadow-[0_18px_48px_-20px_rgba(15,23,42,0.3)] space-y-3.5">
        <div className="flex items-start justify-between gap-4">
          <div className="min-w-0">
            <h2 className="text-sm font-semibold text-[#0F172A] truncate">
              {progress.label}
            </h2>
            <p className="mt-0.5 text-xs text-[#64748B] truncate">
              {progress.detail}
            </p>
          </div>
          <span className="text-xl font-bold font-mono text-[#106C43] tabular-nums leading-none shrink-0">
            {clamped}%
          </span>
        </div>

        <div
          role="progressbar"
          aria-valuenow={clamped}
          aria-valuemin={0}
          aria-valuemax={100}
          aria-label={progress.label}
          className="h-2 w-full bg-[#E2E6EC] rounded-full overflow-hidden"
        >
          <div
            className="h-full w-full bg-[#106C43] origin-left transition-transform duration-150 ease-out"
            style={{ transform: `scaleX(${clamped / 100})` }}
          />
        </div>

        <div className="flex items-center justify-between text-[11px] text-[#64748B] tabular-nums">
          <span>Working offline on this device</span>
          {typeof progress.current === "number" && typeof progress.total === "number" && progress.total > 0 && (
            <span className="font-mono">
              {progress.current} / {progress.total}
            </span>
          )}
        </div>
      </div>
    </div>
  );
};
