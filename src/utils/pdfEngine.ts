import * as pdfjsLib from "pdfjs-dist";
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

export async function renderPdfPageToCanvas(
  buffer: ArrayBuffer,
  pageNumber: number,
  canvas: HTMLCanvasElement,
  scale = 1.4,
  shouldAbort?: () => boolean
): Promise<{ width: number; height: number }> {
  const loadingTask = pdfjsLib.getDocument({
    data: buffer.slice(0),
    useSystemFonts: true,
  });
  try {
    const pdf = await loadingTask.promise;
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
  } finally {
    await loadingTask.destroy().catch(() => {});
  }
}

/**
 * Generates a real, standards-compliant single-page flat PDF invoice in memory
 * so users can immediately test the offline extraction -> Excel export flow.
 */
export function createSampleFlatInvoicePdf(): File {
  const escapePdfText = (str: string) =>
    str.replace(/\\/g, "\\\\").replace(/\(/g, "\\(").replace(/\)/g, "\\)");

  const commands: string[] = [
    "q",
    "0.063 0.424 0.263 rg",
    "40 730 532 42 re f",
    "BT /F2 18 Tf 1 1 1 rg 54 745 Td (TAX INVOICE) Tj ET",
    "BT /F1 10 Tf 0.85 0.96 0.90 rg 420 747 Td (Original Flat PDF Copy) Tj ET",
    "0.06 0.09 0.16 rg",
    "BT /F2 13 Tf 40 700 Td (Northwind Industrial Supply Ltd.) Tj ET",
    "BT /F1 9.5 Tf 0.30 0.35 0.42 rg",
    "40 684 Td (Vendor: Northwind Industrial Supply Ltd.) Tj",
    "0 -14 Td (Tax ID: US-47-8921044) Tj",
    "0 -14 Td (1420 Harborview Blvd, Seattle, WA 98101) Tj",
    "0 -14 Td (Email: billing@northwind-supply.example) Tj",
    "ET",
    "0.96 0.97 0.98 rg 340 632 232 82 re f",
    "0.88 0.90 0.92 RG 0.7 w 340 632 232 82 re S",
    "0.06 0.09 0.16 rg",
    "BT /F2 9.5 Tf 352 696 Td (Invoice No: INV-2026-4812) Tj ET",
    "BT /F1 9.5 Tf 352 680 Td (Invoice Date: 2026-12-18) Tj ET",
    "BT /F1 9.5 Tf 352 664 Td (Due Date: 2027-01-17) Tj ET",
    "BT /F1 9.5 Tf 352 648 Td (PO Number: PO-90341) Tj ET",
    "BT /F2 10 Tf 40 604 Td (Bill To: Crestline Manufacturing Co.) Tj ET",
    "BT /F1 9.5 Tf 0.30 0.35 0.42 rg 40 588 Td (Payment Terms: Net 30) Tj ET",
    "BT /F1 9.5 Tf 0.30 0.35 0.42 rg 40 574 Td (Currency: USD) Tj ET",
    "0.92 0.94 0.96 rg 40 526 532 24 re f",
    "0.06 0.09 0.16 rg",
    "BT /F2 9.5 Tf 50 534 Td (Description) Tj ET",
    "BT /F2 9.5 Tf 330 534 Td (Qty) Tj ET",
    "BT /F2 9.5 Tf 405 534 Td (Unit Price) Tj ET",
    "BT /F2 9.5 Tf 505 534 Td (Line Total) Tj ET",
    `BT /F1 9.5 Tf 50 504 Td (${escapePdfText("Precision Steel Bearings - HS 8482.10")}) Tj ET`,
    "BT /F1 9.5 Tf 335 504 Td (40) Tj ET",
    "BT /F1 9.5 Tf 410 504 Td ($28.50) Tj ET",
    "BT /F1 9.5 Tf 502 504 Td ($1,140.00) Tj ET",
    "0.88 0.90 0.92 RG 0.5 w 40 492 m 572 492 l S",
    "BT /F1 9.5 Tf 50 474 Td (Hydraulic Valve Assembly Kit) Tj ET",
    "BT /F1 9.5 Tf 335 474 Td (12) Tj ET",
    "BT /F1 9.5 Tf 405 474 Td ($115.00) Tj ET",
    "BT /F1 9.5 Tf 502 474 Td ($1,380.00) Tj ET",
    "0.88 0.90 0.92 RG 0.5 w 40 462 m 572 462 l S",
    "BT /F1 9.5 Tf 50 444 Td (Industrial Calibration Certificate) Tj ET",
    "BT /F1 9.5 Tf 338 444 Td (1) Tj ET",
    "BT /F1 9.5 Tf 408 444 Td ($180.00) Tj ET",
    "BT /F1 9.5 Tf 510 444 Td ($180.00) Tj ET",
    "0.88 0.90 0.92 RG 0.5 w 40 432 m 572 432 l S",
    "BT /F1 10 Tf 385 392 Td (Subtotal: $2,700.00) Tj ET",
    "BT /F1 10 Tf 385 372 Td (Sales Tax: $243.00) Tj ET",
    "0.063 0.424 0.263 rg 370 330 202 30 re f",
    "BT /F2 11.5 Tf 1 1 1 rg 385 341 Td (Total Due: $2,943.00) Tj ET",
    "0.40 0.45 0.52 rg",
    "BT /F1 8.5 Tf 40 80 Td (Sample flat PDF generated locally in SheetBridge for testing offline extraction.) Tj ET",
    "Q",
  ];

  const stream = commands.join("\n");
  const objects: string[] = [
    "1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj",
    "2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj",
    "3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R /F2 5 0 R >> >> /Contents 6 0 R >> endobj",
    "4 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj",
    "5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >> endobj",
    `6 0 obj << /Length ${stream.length} >> stream\n${stream}\nendstream endobj`,
  ];

  let pdf = "%PDF-1.4\n";
  const offsets: number[] = [0];
  for (const obj of objects) {
    offsets.push(pdf.length);
    pdf += obj + "\n";
  }
  const xrefPos = pdf.length;
  pdf += `xref\n0 ${objects.length + 1}\n`;
  pdf += "0000000000 65535 f \n";
  for (let i = 1; i < offsets.length; i++) {
    pdf += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
  }
  pdf += `trailer << /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF`;

  const bytes = new TextEncoder().encode(pdf);
  return new File([bytes], "Sample_Invoice_INV-2026-4812.pdf", {
    type: "application/pdf",
  });
}

/**
 * Generates a completely fictional multi-section profile form PDF in memory
 * (zero real customer data) for offline testing of extraction, teaching, and Excel form filling.
 */
export function createSampleProfileFormPdf(): File {
  const esc = (str: string) =>
    str.replace(/\\/g, "\\\\").replace(/\(/g, "\\(").replace(/\)/g, "\\)");

  const rows: [string, string, string, string][] = [
    ["Account Number:", "1000000001", "Date:", "2026-01-15"],
    ["IBAN:", "XX00DEMO0000001000000001", "CIF No:", "90000001"],
    ["Title of Account:", "SAMPLE APPLICANT ONE", "Customer Type:", "Individual"],
    ["Father/ Husband Name:", "SAMPLE FATHER NAME", "Mother Name:", "SAMPLE MOTHER NAME"],
    ["Date of Birth:", "1990-01-01", "Place of Birth:", "Sample City"],
    ["Identity No:", "00000-0000000-0", "Nationality:", "Sample"],
    ["CNIC Issue Date:", "2020-01-01", "CNIC Expiry Date:", "2030-01-01"],
    ["Present Address:", "House 1, Street 2, Sample Town", "City:", "Sample City"],
    ["Permanent Address:", "House 1, Street 2, Sample Town", "City:", "Sample City"],
    ["Mobile No:", "0300-0000000", "Email Address:", "sample.user@example.invalid"],
    ["Marital Status:", "Single", "Gender:", "Male"],
    ["Occupation:", "Engineer", "Monthly Income:", "100000"],
    ["Employer Name:", "Demo Organization Ltd", "Department:", "Operations"],
    ["Designation:", "Analyst", "Account Type:", "Standard Account"],
    ["Currency:", "PKR", "Branch:", "Sample Main"],
    ["Next of Kin Name:", "SAMPLE RELATIVE NAME", "Next of Kin CNIC:", "00000-0000000-1"],
    ["Relationship:", "Brother", "Contact No:", "0300-0000001"],
    ["Account Opening Officer:", "DEMO OFFICER", "Source of Income:", "Salary"],
  ];

  const commands: string[] = [
    "q",
    "0.063 0.424 0.263 rg",
    "32 742 548 34 re f",
    "BT /F2 14 Tf 1 1 1 rg 44 755 Td (STANDARD PROFILE APPLICATION FORM) Tj ET",
    "BT /F1 8.5 Tf 0.85 0.96 0.90 rg 450 756 Td (Fictional Sample PDF) Tj ET",
    "0.94 0.96 0.97 rg 32 710 548 22 re f",
    "0.06 0.09 0.16 rg",
    "BT /F2 9 Tf 42 718 Td (APPLICANT INFORMATION) Tj ET",
  ];

  let y = 684;
  for (const [l1, v1, l2, v2] of rows) {
    commands.push(
      "0.86 0.88 0.91 RG 0.5 w 32 " + (y - 6) + " m 580 " + (y - 6) + " l S",
      "0.30 0.35 0.42 rg",
      `BT /F2 7.5 Tf 38 ${y} Td (${esc(l1)}) Tj ET`,
      "0.06 0.09 0.16 rg",
      `BT /F1 8 Tf 132 ${y} Td (${esc(v1)}) Tj ET`,
      "0.30 0.35 0.42 rg",
      `BT /F2 7.5 Tf 308 ${y} Td (${esc(l2)}) Tj ET`,
      "0.06 0.09 0.16 rg",
      `BT /F1 8 Tf 396 ${y} Td (${esc(v2)}) Tj ET`
    );
    y -= 28;
  }

  commands.push(
    "0.40 0.45 0.52 rg",
    "BT /F1 8 Tf 32 60 Td (All names, IDs, addresses, and numbers in this sample PDF are fictional placeholders created for offline testing.) Tj ET",
    "Q"
  );

  const stream = commands.join("\n");
  const objects: string[] = [
    "1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj",
    "2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj",
    "3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R /F2 5 0 R >> >> /Contents 6 0 R >> endobj",
    "4 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj",
    "5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >> endobj",
    `6 0 obj << /Length ${stream.length} >> stream\n${stream}\nendstream endobj`,
  ];

  let pdf = "%PDF-1.4\n";
  const offsets: number[] = [0];
  for (const obj of objects) {
    offsets.push(pdf.length);
    pdf += obj + "\n";
  }
  const xrefPos = pdf.length;
  pdf += `xref\n0 ${objects.length + 1}\n`;
  pdf += "0000000000 65535 f \n";
  for (let i = 1; i < offsets.length; i++) {
    pdf += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
  }
  pdf += `trailer << /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefPos}\n%%EOF`;

  const bytes = new TextEncoder().encode(pdf);
  return new File([bytes], "Sample_Profile_Form.pdf", {
    type: "application/pdf",
  });
}
