import React, { useEffect, useState } from "react";
import { AlertTriangle, ExternalLink, Search, WifiOff } from "lucide-react";
import { useOnlineStatus } from "../hooks/useOnlineStatus";
import type { SearchLookupResponse } from "../types";

interface OnlineLookupViewProps {
  initialQuery?: string;
  initialContext?: string;
}

const PRESET_QUERIES = [
  "HS tariff code 8482.10 ball bearings standard duty description",
  "Current USD to EUR and GBP exchange rate today",
  "Standard VAT rate in Germany and United Kingdom for industrial goods",
  "How to validate an EU VAT identification number format",
];

export const OnlineLookupView: React.FC<OnlineLookupViewProps> = ({
  initialQuery = "",
  initialContext = "",
}) => {
  const isOnline = useOnlineStatus();
  const [query, setQuery] = useState(initialQuery);
  const [context, setContext] = useState(initialContext);
  const [isLoading, setIsLoading] = useState(false);
  const [result, setResult] = useState<SearchLookupResponse | null>(null);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (initialQuery) setQuery(initialQuery);
    if (initialContext) setContext(initialContext);
  }, [initialQuery, initialContext]);

  const runLookup = async (overrideQuery?: string) => {
    const activeQuery = (overrideQuery ?? query).trim();
    if (!activeQuery) return;
    if (!isOnline) {
      setError("You are currently offline. PDF extraction and Excel export still work locally.");
      return;
    }

    setIsLoading(true);
    setError(null);
    setResult(null);

    try {
      const resp = await fetch("/api/search-lookup", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          query: activeQuery,
          context: context.trim() || undefined,
        }),
      });
      const data = await resp.json();
      if (!resp.ok) {
        throw new Error(data?.error || "Search lookup failed.");
      }
      setResult({
        answer: data.answer || "",
        sources: Array.isArray(data.sources) ? data.sources : [],
      });
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : "Could not reach the online lookup service."
      );
    } finally {
      setIsLoading(false);
    }
  };

  return (
    <div className="space-y-5 max-w-4xl">
      <div className="bg-white border border-[#E2E6EC] rounded-lg p-5">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div>
            <h2 className="text-base font-semibold text-[#0F172A]">
              Reference lookup (optional online)
            </h2>
            <p className="mt-1 text-sm text-[#475569]">
              Verify up-to-date HS tariff codes, tax/VAT rates, currency exchange rates, or vendor details extracted from PDFs using Google Search grounding. Core PDF-to-Excel extraction stays 100% offline.
            </p>
          </div>
          {!isOnline && (
            <div className="inline-flex items-center gap-1.5 text-xs font-medium text-[#92400E] shrink-0">
              <WifiOff className="w-3.5 h-3.5" aria-hidden="true" />
              Offline right now
            </div>
          )}
        </div>

        <form
          onSubmit={(e) => {
            e.preventDefault();
            runLookup();
          }}
          className="mt-4 space-y-3"
        >
          <div className="flex flex-col sm:flex-row gap-2.5">
            <div className="relative flex-1">
              <Search
                className="w-4 h-4 text-[#64748B] absolute left-3 top-1/2 -translate-y-1/2"
                aria-hidden="true"
              />
              <input
                type="text"
                value={query}
                onChange={(e) => setQuery(e.target.value)}
                placeholder="Ask about an HS code, tax rate, currency conversion, or vendor..."
                className="w-full pl-9 pr-3 py-2.5 text-sm bg-white border border-[#D4DAE3] rounded-md focus:outline-none focus:ring-2 focus:ring-[#106C43]/30"
              />
            </div>
            <button
              type="submit"
              disabled={isLoading || !query.trim() || !isOnline}
              className="px-5 py-2.5 text-sm font-medium text-white bg-[#106C43] rounded-md hover:bg-[#0D5A37] transition-colors whitespace-nowrap shrink-0 disabled:opacity-50"
            >
              {isLoading ? "Searching..." : "Search"}
            </button>
          </div>

          {context && (
            <div className="flex items-center justify-between gap-2 text-xs text-[#475569] bg-[#F8FAFC] border border-[#E2E6EC] rounded-md px-3 py-2">
              <span className="truncate">
                Context from PDF: <span className="font-mono">{context}</span>
              </span>
              <button
                type="button"
                onClick={() => setContext("")}
                className="text-[#64748B] hover:text-[#0F172A] shrink-0"
              >
                Clear
              </button>
            </div>
          )}
        </form>

        <div className="mt-4 pt-4 border-t border-[#ECEFF4]">
          <p className="text-xs text-[#64748B] mb-2">Common lookups</p>
          <div className="flex flex-wrap gap-2">
            {PRESET_QUERIES.map((preset) => (
              <button
                key={preset}
                type="button"
                disabled={isLoading || !isOnline}
                onClick={() => {
                  setQuery(preset);
                  runLookup(preset);
                }}
                className="px-3 py-1.5 text-xs text-[#334155] bg-[#F8FAFC] border border-[#E2E6EC] rounded-md hover:bg-[#F1F5F9] hover:border-[#CBD5E1] transition-colors text-left disabled:opacity-50"
              >
                {preset}
              </button>
            ))}
          </div>
        </div>
      </div>

      {error && (
        <div className="flex items-start gap-3 px-4 py-3 text-sm text-[#991B1B] bg-[#FEF2F2] border border-[#FECACA] rounded-md">
          <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" aria-hidden="true" />
          <span>{error}</span>
        </div>
      )}

      {isLoading && (
        <div className="bg-white border border-[#E2E6EC] rounded-lg p-6 space-y-3">
          <div className="h-4 w-48 bg-[#E2E8F0] rounded animate-pulse" />
          <div className="h-3.5 w-full bg-[#F1F5F9] rounded animate-pulse" />
          <div className="h-3.5 w-5/6 bg-[#F1F5F9] rounded animate-pulse" />
          <div className="h-3.5 w-2/3 bg-[#F1F5F9] rounded animate-pulse" />
        </div>
      )}

      {result && !isLoading && (
        <div className="bg-white border border-[#E2E6EC] rounded-lg p-5 space-y-4">
          <div className="text-sm text-[#1E293B] leading-relaxed whitespace-pre-wrap">
            {result.answer}
          </div>

          {result.sources.length > 0 && (
            <div className="pt-4 border-t border-[#ECEFF4]">
              <h3 className="text-xs font-semibold text-[#334155] mb-2">
                Verified sources
              </h3>
              <ul className="space-y-1.5">
                {result.sources.map((src) => (
                  <li key={src.url}>
                    <a
                      href={src.url}
                      target="_blank"
                      rel="noopener noreferrer"
                      className="inline-flex items-center gap-1.5 text-xs text-[#106C43] hover:underline break-all"
                    >
                      <ExternalLink className="w-3 h-3 shrink-0" aria-hidden="true" />
                      <span>{src.title || src.url}</span>
                    </a>
                  </li>
                ))}
              </ul>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
