import React, { useEffect, useMemo, useRef, useState } from "react";
import type { FormPrintConfig } from "../types";
import {
  buildPrintableDocumentHtml,
  getPaperDimensionsPx,
  type RenderedFormPage,
} from "../utils/formPdfRenderer";

interface PreviewPageFrameProps {
  page: RenderedFormPage;
  config: FormPrintConfig;
  workbookName: string;
  zoom: number;
}

/**
 * Memoized lazy-rendered iframe preview for a single printable Excel form page.
 * Renders HTML only when near the viewport to keep multi-sheet scrolling fast.
 */
export const PreviewPageFrame: React.FC<PreviewPageFrameProps> = React.memo(
  ({ page, config, workbookName, zoom }) => {
    const containerRef = useRef<HTMLDivElement>(null);
    const iframeRef = useRef<HTMLIFrameElement>(null);
    const ps = config.useExcelPrintSetup !== false ? page.printSetup : undefined;
    const effectivePaper = ps?.paperSize || config.paperSize;
    const effectiveOrientation = ps?.orientation || config.orientation;
    const paperDims = useMemo(
      () => getPaperDimensionsPx(effectivePaper, effectiveOrientation),
      [effectivePaper, effectiveOrientation]
    );
    const [contentHeightPx, setContentHeightPx] = useState<number>(
      paperDims.minHeightPx + 32
    );
    const [isNearViewport, setIsNearViewport] = useState<boolean>(
      () => typeof IntersectionObserver === "undefined"
    );

    useEffect(() => {
      const el = containerRef.current;
      if (!el || typeof IntersectionObserver === "undefined") {
        setIsNearViewport(true);
        return;
      }
      const observer = new IntersectionObserver(
        (entries) => {
          for (const entry of entries) {
            if (entry.isIntersecting) {
              setIsNearViewport(true);
            } else {
              setIsNearViewport(false);
            }
          }
        },
        { rootMargin: "600px 0px" }
      );
      observer.observe(el);
      return () => observer.disconnect();
    }, [page.id]);

    const previewHtml = useMemo(() => {
      if (!isNearViewport) return "";
      return buildPrintableDocumentHtml([page], config, workbookName, {
        previewMode: true,
      });
    }, [isNearViewport, page, config, workbookName]);

    const measureHeight = () => {
      try {
        const doc = iframeRef.current?.contentDocument;
        if (!doc) return;
        const bodyH = doc.body?.scrollHeight || 0;
        const docH = doc.documentElement?.scrollHeight || 0;
        const measured = Math.max(paperDims.minHeightPx + 24, bodyH, docH);
        setContentHeightPx(measured);
      } catch {
        setContentHeightPx(paperDims.minHeightPx + 32);
      }
    };

    useEffect(() => {
      setContentHeightPx(paperDims.minHeightPx + 32);
    }, [paperDims.minHeightPx]);

    const scale = zoom / 100;
    const naturalFrameW = paperDims.widthPx + 32;

    return (
      <div
        ref={containerRef}
        className="mx-auto relative"
        style={{
          width: `${Math.round(naturalFrameW * scale)}px`,
          height: `${Math.round(contentHeightPx * scale)}px`,
        }}
      >
        {isNearViewport ? (
          <iframe
            ref={iframeRef}
            title={`Preview page ${page.pageNumber} — ${page.sheetName}`}
            srcDoc={previewHtml}
            sandbox="allow-same-origin"
            onLoad={measureHeight}
            scrolling="no"
            className="border-0 bg-transparent block origin-top-left"
            style={{
              width: `${naturalFrameW}px`,
              height: `${contentHeightPx}px`,
              transform: scale === 1 ? undefined : `scale(${scale})`,
              transformOrigin: "top left",
            }}
          />
        ) : (
          <div
            className="bg-white border border-[#E2E8F0] rounded-sm shadow-sm flex items-center justify-center text-xs text-[#94A3B8] origin-top-left"
            style={{
              width: `${naturalFrameW}px`,
              height: `${contentHeightPx}px`,
              transform: scale === 1 ? undefined : `scale(${scale})`,
              transformOrigin: "top left",
            }}
          >
            Page {page.pageNumber} · {page.sheetName}
          </div>
        )}
      </div>
    );
  }
);
