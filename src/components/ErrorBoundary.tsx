import React from "react";
import { AlertTriangle, RotateCcw } from "lucide-react";

interface ErrorBoundaryState {
  hasError: boolean;
  message: string;
}

/**
 * Production crash shield for Windows/PWA users so unexpected errors never leave
 * a blank white window while keeping all saved localStorage/IndexedDB records safe.
 */
export class ErrorBoundary extends React.Component<
  { children: React.ReactNode },
  ErrorBoundaryState
> {
  constructor(props: { children: React.ReactNode }) {
    super(props);
    this.state = { hasError: false, message: "" };
  }

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return {
      hasError: true,
      message: error?.message || "An unexpected interface error occurred.",
    };
  }

  componentDidCatch(error: Error) {
    console.error("SheetBridge UI error:", error);
  }

  render() {
    if (!this.state.hasError) {
      return this.props.children;
    }

    return (
      <div className="min-h-screen flex items-center justify-center bg-[#F6F7F9] p-6">
        <div className="w-full max-w-[440px] bg-white border border-[#E2E8F0] rounded-lg p-7 space-y-4">
          <div className="w-10 h-10 rounded-md bg-[#FEF2F2] text-[#991B1B] flex items-center justify-center">
            <AlertTriangle className="w-5 h-5" aria-hidden="true" />
          </div>
          <div>
            <h1 className="text-base font-semibold text-[#0F172A]">
              Something interrupted SheetBridge
            </h1>
            <p className="mt-1.5 text-sm text-[#475569] leading-relaxed">
              Your saved templates, rows, and Excel workbooks remain safe on this device. Reload the window to continue.
            </p>
            {this.state.message && (
              <p className="mt-3 px-3 py-2 text-xs font-mono text-[#991B1B] bg-[#FEF2F2] border border-[#FECACA] rounded-md break-words">
                {this.state.message}
              </p>
            )}
          </div>
          <button
            type="button"
            onClick={() => window.location.reload()}
            title="Reload the SheetBridge window to recover from the error — your saved work stays safe on this device"
            className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-white bg-[#0C6B41] rounded-md hover:bg-[#095534] transition-colors"
          >
            <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
            Reload SheetBridge
          </button>
        </div>
      </div>
    );
  }
}
