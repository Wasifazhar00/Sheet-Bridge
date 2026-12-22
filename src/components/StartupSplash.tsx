import React from "react";

interface StartupSplashProps {
  visible: boolean;
  percent: number;
  stage: string;
}

/**
 * Clean Windows desktop startup splash driven by real local hydration milestones.
 * Fades out immediately when the workspace is ready (no artificial waiting).
 */
export const StartupSplash: React.FC<StartupSplashProps> = ({ visible, percent, stage }) => {
  const clamped = Math.max(0, Math.min(100, Math.round(percent)));

  return (
    <div
      aria-hidden={!visible}
      className={`fixed inset-0 z-50 flex items-center justify-center bg-[#F6F7F9] transition-opacity duration-250 ease-out ${
        visible ? "opacity-100" : "opacity-0 pointer-events-none"
      }`}
    >
      <div className="w-full max-w-[360px] mx-4 bg-white border border-[#E2E6EC] rounded-lg px-8 py-8 shadow-[0_12px_36px_-18px_rgba(15,23,42,0.2)]">
        <div className="flex items-center gap-3">
          <img
            src={`${(typeof import.meta !== "undefined" && import.meta.env?.BASE_URL) || "/"}icon.svg`}
            alt=""
            className="w-9 h-9 rounded-md shrink-0"
            referrerPolicy="no-referrer"
          />
          <div>
            <h1 className="text-[17px] font-bold tracking-tight text-[#0F172A] leading-tight">
              SheetBridge
            </h1>
            <p className="text-xs text-[#64748B]">Offline PDF to Excel Desktop</p>
          </div>
        </div>

        <div className="mt-7 space-y-2">
          <div className="flex items-baseline justify-between gap-2 text-xs">
            <span className="text-[#475569] truncate">{stage}</span>
            <span className="font-mono font-semibold text-[#0F172A] tabular-nums shrink-0">
              {clamped}%
            </span>
          </div>
          <div
            role="progressbar"
            aria-valuenow={clamped}
            aria-valuemin={0}
            aria-valuemax={100}
            aria-label="Application startup progress"
            className="h-1.5 w-full bg-[#E2E6EC] rounded-full overflow-hidden"
          >
            <div
              className="h-full w-full bg-[#106C43] origin-left transition-transform duration-150 ease-out"
              style={{ transform: `scaleX(${clamped / 100})` }}
            />
          </div>
        </div>

        <p className="mt-6 text-[11px] text-[#94A3B8]">
          All processing runs locally on this computer
        </p>
      </div>
    </div>
  );
};
