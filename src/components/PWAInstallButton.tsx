import React, { useState } from "react";
import { Download, X } from "lucide-react";
import { usePWAInstall } from "../hooks/usePWAInstall";

export const PWAInstallButton: React.FC = () => {
  const { isInstallable, isInstalled, isIOS, install } = usePWAInstall();
  const [showIOSGuide, setShowIOSGuide] = useState(false);

  if (isInstalled) {
    return null;
  }

  if (isInstallable) {
    return (
      <button
        type="button"
        onClick={install}
        title="Install SheetBridge as a standalone offline app window on your desktop or taskbar"
        className="inline-flex items-center gap-2 px-3.5 py-2 text-xs font-medium text-[#0F172A] bg-white border border-[#CBD5E1] rounded-md hover:bg-[#F1F4F8] transition-colors whitespace-nowrap shrink-0"
      >
        <Download className="w-3.5 h-3.5" aria-hidden="true" />
        Install App
      </button>
    );
  }

  if (isIOS) {
    return (
      <>
        <button
          type="button"
          onClick={() => setShowIOSGuide(true)}
          title="View instructions to add SheetBridge to your home screen for standalone offline use"
          className="inline-flex items-center gap-2 px-3.5 py-2 text-xs font-medium text-[#0F172A] bg-white border border-[#CBD5E1] rounded-md hover:bg-[#F1F4F8] transition-colors whitespace-nowrap shrink-0"
        >
          <Download className="w-3.5 h-3.5" aria-hidden="true" />
          Install App
        </button>

        {showIOSGuide && (
          <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4">
            <div className="w-full max-w-sm bg-white border border-[#E2E8F0] rounded-lg p-6 shadow-lg">
              <div className="flex items-start justify-between gap-4">
                <h3 className="text-base font-semibold text-[#0F172A]">
                  Install SheetBridge
                </h3>
                <button
                  type="button"
                  onClick={() => setShowIOSGuide(false)}
                  title="Close the installation instructions popup"
                  aria-label="Close"
                  className="text-[#64748B] hover:text-[#0F172A] p-1"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
              <p className="mt-3 text-sm leading-relaxed text-[#475569]">
                1. Open the browser share menu.
                <br />
                2. Select <strong>Add to Home Screen</strong> to use SheetBridge offline as a standalone app.
              </p>
              <button
                type="button"
                onClick={() => setShowIOSGuide(false)}
                title="Close this guide and return to SheetBridge"
                className="mt-5 w-full py-2 px-4 text-sm font-medium text-white bg-[#0C6B41] rounded-md hover:bg-[#095534] transition-colors"
              >
                Got it
              </button>
            </div>
          </div>
        )}
      </>
    );
  }

  return null;
};
