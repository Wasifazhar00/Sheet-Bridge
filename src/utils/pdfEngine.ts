import "./pdfCompat";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import type { ColumnSide, ParsedPdfDocument, PdfLine, PdfTextToken, ProgressCallback } from "../types";

import { extractStructuredFormPairs } from "./tableParser";
import { recognizeCanvasOfflineOcr } from "./ocrEngine";
import { detectScript, hasLatin, hasUrdu, isCorruptedGlyphNoise, normalizeUrduText, stripCorruptedGlyphs } from "./urduText";

// Use Vite BASE_URL so both web PWA ("/pdf.worker.min.mjs") and Electron file:// ("./pdf.worker.min.mjs") work offline
const baseUrl = (typeof import.meta !== "undefined" && import.meta.env?.BASE_URL) || "/";
pdfjsLib.GlobalWorkerOptions.workerSrc = `${baseUrl}pdf.worker.min.mjs`;

interface RawTextItem {
  str: string;
  transform: number[];
  width: number;
  height: number;
  hasEOL?: boolean;
}

/**
 * Joins tokens belonging to one horizontal text run / column segment.
 * Preserves logical reading order for RTL Urdu runs when a PDF emits Urdu
 * glyphs right-to-left or separated into tiny glyph tokens.
 */
function joinRunTokens(runTokens: PdfTextToken[]): string {
  if (runTokens.length === 0) return "";
  const sorted = [...runTokens].sort((a, b) => a.x - b.x);
  let out = "";
  for (let i = 0; i < sorted.length; i++) {
    const cur = sorted[i];
    if (i > 0) {
      const prev = sorted[i - 1];
      const gap = cur.x - (prev.x + prev.width);
      // Avoid inserting bogus spaces between tightly connected Arabic/Urdu glyphs
      const bothUrdu = hasUrdu(prev.text) && hasUrdu(cur.text);
      const smallGap = gap < Math.max(1.8, prev.height * 0.16);
      if (bothUrdu && smallGap) {
        out += cur.text;
        continue;
      }
      out += gap > Math.max(16, prev.height * 1.5) ? "   " : " ";
    }
    out += cur.text;
  }
  return normalizeUrduText(out);
}

/**
 * Splits a single horizontal PDF row into left/right column clusters when a large
 * horizontal gap exists (e.g. side-by-side English | Urdu forms or dual-column invoices).
 */
function splitRowIntoColumnSegments(
  rowTokens: PdfTextToken[],
  pageWidth: number
): { tokens: PdfTextToken[]; column: ColumnSide }[] {
  const sorted = [...rowTokens].sort((a, b) => a.x - b.x);
  if (sorted.length < 2) {
    return [{ tokens: sorted, column: "full" }];
  }

  const midX = pageWidth * 0.5;
  let splitIndex = -1;
  let bestGap = 0;

  for (let i = 1; i < sorted.length; i++) {
    const prev = sorted[i - 1];
    const cur = sorted[i];
    const gap = cur.x - (prev.x + prev.width);
    const gapCenter = prev.x + prev.width + gap / 2;

    const scriptSwitch =
      (hasLatin(prev.text) && hasUrdu(cur.text)) ||
      (hasUrdu(prev.text) && hasLatin(cur.text));

    const minGap = scriptSwitch
      ? Math.max(16, pageWidth * 0.032)
      : Math.max(42, pageWidth * 0.085);

    const nearCenter = gapCenter >= pageWidth * 0.24 && gapCenter <= pageWidth * 0.76;

    if (gap >= minGap && nearCenter && gap > bestGap) {
      bestGap = gap;
      splitIndex = i;
    }
  }

  if (splitIndex > 0) {
    const leftTokens = sorted.slice(0, splitIndex);
    const rightTokens = sorted.slice(splitIndex);
    const leftLen = leftTokens.map((t) => t.text).join("").trim().length;
    const rightLen = rightTokens.map((t) => t.text).join("").trim().length;
    if (leftLen >= 2 && rightLen >= 2) {
      const leftAvg = leftTokens.reduce((s, t) => s + t.x, 0) / leftTokens.length;
      const rightAvg = rightTokens.reduce((s, t) => s + t.x, 0) / rightTokens.length;
      if (rightAvg > leftAvg && rightAvg >= midX * 0.7) {
        return [
          { tokens: leftTokens, column: "left" },
          { tokens: rightTokens, column: "right" },
        ];
      }
    }
  }

  return [{ tokens: sorted, column: "full" }];
}

function groupItemsIntoLinesAndSegments(
  items: RawTextItem[],
  pageNumber: number,
  pageWidth: number
): { lines: PdfLine[]; segments: PdfLine[]; rawTokens: PdfTextToken[]; splitCount: number } {
  const rawTokens: PdfTextToken[] = [];
  const tokens: PdfTextToken[] = [];

  for (const item of items) {
    if (!("str" in item) || !item.str) continue;
    const rawStr = item.str.replace(/\u00a0/g, " ").trim();
    if (!rawStr) continue;
    const x = item.transform?.[4] ?? 0;
    const y = item.transform?.[5] ?? 0;
    const height = Math.abs(item.height || item.transform?.[3] || 10);
    const width = Math.abs(item.width || 0);
    rawTokens.push({ text: rawStr, x, y, width, height });

    if (isCorruptedGlyphNoise(rawStr)) continue;
    const cleaned = stripCorruptedGlyphs(normalizeUrduText(rawStr));
    if (!cleaned) continue;
    tokens.push({ text: cleaned, x, y, width, height });
  }

  tokens.sort((a, b) => {
    const yDiff = b.y - a.y;
    if (Math.abs(yDiff) > 3.5) return yDiff;
    return a.x - b.x;
  });

  const rows: PdfTextToken[][] = [];
  for (const token of tokens) {
    const lastRow = rows[rows.length - 1];
    if (!lastRow) {
      rows.push([token]);
      continue;
    }
    const avgY = lastRow.reduce((sum, t) => sum + t.y, 0) / lastRow.length;
    const tolerance = Math.max(3.8, Math.min(lastRow[0].height, token.height) * 0.48);
    if (Math.abs(token.y - avgY) <= tolerance) {
      lastRow.push(token);
    } else {
      rows.push([token]);
    }
  }

  const lines: PdfLine[] = [];
  const segments: PdfLine[] = [];
  let splitCount = 0;

  rows.forEach((rowTokens, idx) => {
    rowTokens.sort((a, b) => a.x - b.x);
    const avgY = Math.round((rowTokens.reduce((sum, t) => sum + t.y, 0) / rowTokens.length) * 10) / 10;
    const fullText = joinRunTokens(rowTokens);
    if (!fullText) return;

    lines.push({
      id: `p${pageNumber}-l${idx}`,
      page: pageNumber,
      y: avgY,
      x: Math.round(rowTokens[0].x * 10) / 10,
      text: fullText,
      tokens: rowTokens,
      column: "full",
      script: detectScript(fullText),
    });

    const splitParts = splitRowIntoColumnSegments(rowTokens, pageWidth);
    if (splitParts.length > 1) {
      splitCount += 1;
    }
    splitParts.forEach((part, pIdx) => {
      const segText = joinRunTokens(part.tokens);
      if (!segText) return;
      segments.push({
        id: `p${pageNumber}-l${idx}-c${pIdx}`,
        page: pageNumber,
        y: avgY,
        x: Math.round(part.tokens[0].x * 10) / 10,
        text: segText,
        tokens: part.tokens,
        column: part.column,
        script: detectScript(segText),
      });
    });
  });

  return { lines, segments, rawTokens, splitCount };
}

const yieldUi = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

export interface ParsePdfOptions {
  enableOfflineOcr?: boolean;
}

export async function parseFlatPdf(
  file: File,
  onProgress?: ProgressCallback,
  options?: ParsePdfOptions
): Promise<ParsedPdfDocument> {
  onProgress?.({ percent: 6, detail: `Reading ${file.name}...` });
  const originalBuffer = await file.arrayBuffer();
  onProgress?.({ percent: 14, detail: `Opening PDF structure...` });
  await yieldUi();

  const loadingTask = pdfjsLib.getDocument({
    data: originalBuffer.slice(0),
    useSystemFonts: true,
  });

  let pageCount = 0;
  const allLines: PdfLine[] = [];
  const allSegments: PdfLine[] = [];
  const pageTokenList: { page: number; width: number; height: number; tokens: PdfTextToken[] }[] = [];
  const pageDimensions: Record<number, { width: number; height: number }> = {};
  let totalSplitRows = 0;
  let ocrUsed = false;
  let ocrConfSum = 0;
  let ocrPageCount = 0;

  try {
    const pdf = await loadingTask.promise;
    pageCount = pdf.numPages;

    for (let pageNum = 1; pageNum <= pageCount; pageNum++) {
      const startPct = 16 + Math.round(((pageNum - 1) / pageCount) * 64);
      onProgress?.({
        percent: startPct,
        detail: `${file.name} — Page ${pageNum} of ${pageCount}`,
        current: pageNum,
        total: pageCount,
      });
      const page = await pdf.getPage(pageNum);
      try {
        const viewport = page.getViewport({ scale: 1 });
        const content = await page.getTextContent();
        const items = content.items as unknown as RawTextItem[];
        const w = viewport.width || 612;
        const h = viewport.height || 792;
        pageDimensions[pageNum] = { width: Math.round(w), height: Math.round(h) };

        let { lines, segments, rawTokens, splitCount } = groupItemsIntoLinesAndSegments(
          items,
          pageNum,
          w
        );

        const digitalCharCount = lines
          .map((l) => l.text)
          .join("")
          .replace(/\s+/g, "").length;

        // Automatic 100% offline EN + UR OCR fallback when a PDF page is a scan (no selectable text)
        if (
          digitalCharCount < 8 &&
          options?.enableOfflineOcr !== false &&
          typeof document !== "undefined"
        ) {
          const ocrScale = 2.0;
          const ocrViewport = page.getViewport({ scale: ocrScale });
          const offscreen = document.createElement("canvas");
          offscreen.width = Math.max(1, Math.floor(ocrViewport.width));
          offscreen.height = Math.max(1, Math.floor(ocrViewport.height));
          const offCtx = offscreen.getContext("2d");

          try {
            if (offCtx) {
              offCtx.fillStyle = "#FFFFFF";
              offCtx.fillRect(0, 0, offscreen.width, offscreen.height);
              onProgress?.({
                percent: startPct + 2,
                detail: `Offline EN+UR OCR on page ${pageNum} of ${pageCount}...`,
                current: pageNum,
                total: pageCount,
              });

              await page.render({
                canvas: offscreen,
                canvasContext: offCtx,
                viewport: ocrViewport,
              }).promise;

              const ocrResult = await recognizeCanvasOfflineOcr(
                offscreen,
                w,
                h,
                ocrScale,
                (sub) => {
                  const span = Math.round((64 / pageCount) * sub);
                  onProgress?.({
                    percent: Math.min(82, startPct + span),
                    detail: `Offline EN+UR OCR on page ${pageNum}/${pageCount} (${Math.round(sub * 100)}%)`,
                    current: pageNum,
                    total: pageCount,
                  });
                }
              );

              if (ocrResult.tokens.length > 0) {
                ocrUsed = true;
                ocrConfSum += ocrResult.avgConfidence;
                ocrPageCount += 1;

                const fakeItems: RawTextItem[] = ocrResult.tokens.map((tok) => ({
                  str: tok.text,
                  transform: [1, 0, 0, tok.height, tok.x, tok.y],
                  width: tok.width,
                  height: tok.height,
                }));
                const ocrGrouped = groupItemsIntoLinesAndSegments(fakeItems, pageNum, w);
                lines = ocrGrouped.lines;
                segments = ocrGrouped.segments;
                rawTokens = ocrGrouped.rawTokens;
                splitCount = ocrGrouped.splitCount;
              }
            }
          } catch {
            // Keep gracefully empty if OCR worker fails on an unusual scan
          } finally {
            offscreen.width = 0;
            offscreen.height = 0;
          }
        }

        allLines.push(...lines);
        allSegments.push(...segments);
        pageTokenList.push({ page: pageNum, width: w, height: h, tokens: rawTokens });
        totalSplitRows += splitCount;
      } finally {
        page.cleanup?.();
      }
      const endPct = 16 + Math.round((pageNum / pageCount) * 64);
      onProgress?.({
        percent: endPct,
        detail: `${file.name} — Page ${pageNum} of ${pageCount}`,
        current: pageNum,
        total: pageCount,
      });
      await yieldUi();
    }
  } finally {
    await loadingTask.destroy().catch(() => {});
  }

  onProgress?.({ percent: 86, detail: "Detecting tables, sections & bilingual fields..." });
  await yieldUi();
  const { pairs, hasLegacyEncodedUrdu } = extractStructuredFormPairs(pageTokenList);
  const fullText = allLines.map((l) => l.text).join("\n");
  const hasTextLayer = fullText.replace(/\s+/g, "").length >= 10;
  const script = detectScript(fullText);
  const hasSideBySideColumns = totalSplitRows >= 2;
  const ocrConfidence = ocrPageCount > 0 ? Math.round(ocrConfSum / ocrPageCount) : undefined;

  onProgress?.({ percent: 100, detail: `Finished ${file.name}` });

  return {
    fileName: file.name,
    fileSize: file.size,
    pageCount,
    lines: allLines,
    segments: allSegments,
    pairs,
    fullText,
    hasTextLayer,
    ocrUsed,
    ocrConfidence,
    pageDimensions,
    script,
    hasSideBySideColumns,
    hasLegacyEncodedUrdu,
    extractedAt: new Date().toISOString(),
    buffer: originalBuffer,
  };
}

const MAX_RENDER_PDF_CACHE = 2;
const renderPdfCache = new Map<
  ArrayBuffer,
  { loadingTask: pdfjsLib.PDFDocumentLoadingTask; pdfPromise: Promise<pdfjsLib.PDFDocumentProxy> }
>();

function getCachedRenderPdf(buffer: ArrayBuffer): Promise<pdfjsLib.PDFDocumentProxy> {
  const existing = renderPdfCache.get(buffer);
  if (existing) {
    renderPdfCache.delete(buffer);
    renderPdfCache.set(buffer, existing);
    return existing.pdfPromise;
  }

  while (renderPdfCache.size >= MAX_RENDER_PDF_CACHE) {
    const oldestKey = renderPdfCache.keys().next().value;
    if (!oldestKey) break;
    const oldest = renderPdfCache.get(oldestKey);
    renderPdfCache.delete(oldestKey);
    oldest?.loadingTask.destroy().catch(() => {});
  }

  const loadingTask = pdfjsLib.getDocument({
    data: buffer.slice(0),
    useSystemFonts: true,
  });
  const pdfPromise = loadingTask.promise.catch((err) => {
    const cur = renderPdfCache.get(buffer);
    if (cur?.loadingTask === loadingTask) {
      renderPdfCache.delete(buffer);
    }
    loadingTask.destroy().catch(() => {});
    throw err;
  });
  renderPdfCache.set(buffer, { loadingTask, pdfPromise });
  return pdfPromise;
}

export async function renderPdfPageToCanvas(
  buffer: ArrayBuffer,
  pageNumber: number,
  canvas: HTMLCanvasElement,
  scale = 1.4,
  shouldAbort?: () => boolean
): Promise<{ width: number; height: number }> {
  const pdf = await getCachedRenderPdf(buffer);
  if (shouldAbort?.()) return { width: 0, height: 0 };
  const safePage = Math.max(1, Math.min(pageNumber, pdf.numPages));
  const page = await pdf.getPage(safePage);
  try {
    if (shouldAbort?.()) return { width: 0, height: 0 };
    const viewport = page.getViewport({ scale });

    const ctx = canvas.getContext("2d");
    if (!ctx) {
      throw new Error("Canvas context unavailable");
    }

    const outputScale = window.devicePixelRatio || 1;
    canvas.width = Math.floor(viewport.width * outputScale);
    canvas.height = Math.floor(viewport.height * outputScale);
    canvas.style.width = `${Math.floor(viewport.width)}px`;
    canvas.style.height = `${Math.floor(viewport.height)}px`;

    ctx.setTransform(outputScale, 0, 0, outputScale, 0, 0);
    ctx.fillStyle = "#FFFFFF";
    ctx.fillRect(0, 0, viewport.width, viewport.height);

    const renderTask = page.render({
      canvas,
      canvasContext: ctx,
      viewport,
    });
    await renderTask.promise;

    return { width: viewport.width, height: viewport.height };
  } finally {
    page.cleanup?.();
  }
}

