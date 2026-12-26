import type { Worker } from "tesseract.js";
import type { PdfTextToken } from "../types";

const OCR_CONTRAST_LUT = new Uint8Array(256);
for (let v = 0; v < 256; v++) {
  if (v > 218) OCR_CONTRAST_LUT[v] = 255;
  else if (v < 65) OCR_CONTRAST_LUT[v] = 0;
  else OCR_CONTRAST_LUT[v] = Math.max(0, Math.min(255, Math.round(((v - 65) / 153) * 255)));
}

let sharedWorkerPromise: Promise<Worker> | null = null;
let workerQueue: Promise<unknown> = Promise.resolve();

function getOfflineOcrPaths() {
  const rawBase =
    typeof import.meta !== "undefined" && import.meta.env?.BASE_URL
      ? import.meta.env.BASE_URL
      : "/";
  const base = rawBase.endsWith("/") ? rawBase : `${rawBase}/`;
  return {
    workerPath: `${base}ocr/worker.min.js`,
    corePath: `${base}ocr`,
    langPath: `${base}ocr/lang`,
  };
}

async function getSharedOcrWorker(): Promise<Worker> {
  if (!sharedWorkerPromise) {
    sharedWorkerPromise = (async () => {
      const paths = getOfflineOcrPaths();
      const { createWorker } = await import("tesseract.js");
      const worker = await createWorker(["eng", "urd"], 1, {
        workerPath: paths.workerPath,
        corePath: paths.corePath,
        langPath: paths.langPath,
        workerBlobURL: false,
        gzip: true,
        cacheMethod: "readOnly",
      });
      return worker;
    })();
    sharedWorkerPromise.catch(() => {
      sharedWorkerPromise = null;
    });
  }
  return sharedWorkerPromise;
}

export async function terminateOfflineOcrWorker(): Promise<void> {
  if (!sharedWorkerPromise) return;
  try {
    const worker = await sharedWorkerPromise;
    await worker.terminate();
  } catch {
    // Ignore cleanup errors
  } finally {
    sharedWorkerPromise = null;
  }
}

/**
 * Enhances scanned PDF page contrast in pure grayscale so light paper texture
 * becomes crisp white (#FFFFFF) and faint English/Urdu strokes remain sharp.
 */
export function preprocessCanvasForOcr(source: HTMLCanvasElement): HTMLCanvasElement {
  const out = document.createElement("canvas");
  out.width = source.width;
  out.height = source.height;
  const ctx = out.getContext("2d");
  if (!ctx) return source;

  ctx.drawImage(source, 0, 0);
  const imgData = ctx.getImageData(0, 0, out.width, out.height);
  const data = imgData.data;

  for (let i = 0; i < data.length; i += 4) {
    const lumIdx = (77 * data[i] + 150 * data[i + 1] + 29 * data[i + 2]) >> 8;
    const boosted = OCR_CONTRAST_LUT[lumIdx];

    data[i] = boosted;
    data[i + 1] = boosted;
    data[i + 2] = boosted;
    data[i + 3] = 255;
  }

  ctx.putImageData(imgData, 0, 0);
  return out;
}

function isPureNoiseToken(text: string): boolean {
  const trimmed = text.trim();
  if (!trimmed) return true;
  if (/^[|_\\/\-–—.~`'^*+=\[\]{}()<>•·]+$/.test(trimmed)) return true;
  return false;
}

export interface OfflineOcrResult {
  tokens: PdfTextToken[];
  avgConfidence: number;
  rawText: string;
}

/**
 * Recognizes English + Urdu text offline from a rendered page canvas and maps word boxes
 * back into PDF.js bottom-left point coordinates for seamless table parsing & highlighting.
 */
export async function recognizeCanvasOfflineOcr(
  sourceCanvas: HTMLCanvasElement,
  pageWidthPts: number,
  pageHeightPts: number,
  renderScale: number,
  onProgress?: (progress01: number) => void
): Promise<OfflineOcrResult> {
  const task = async (): Promise<OfflineOcrResult> => {
    const worker = await getSharedOcrWorker();
    const cleanedCanvas = preprocessCanvasForOcr(sourceCanvas);
    let result;
    try {
      onProgress?.(0.15);
      result = await worker.recognize(
        cleanedCanvas,
        {},
        { blocks: true, text: true }
      );
      onProgress?.(0.95);
    } finally {
      if (cleanedCanvas !== sourceCanvas) {
        cleanedCanvas.width = 0;
        cleanedCanvas.height = 0;
      }
    }

    const tokens: PdfTextToken[] = [];
    let confSum = 0;
    let confCount = 0;

    const blocks = result.data?.blocks ?? [];
    for (const block of blocks) {
      for (const para of block.paragraphs ?? []) {
        for (const line of para.lines ?? []) {
          for (const word of line.words ?? []) {
            const txt = (word.text || "").trim();
            const conf = typeof word.confidence === "number" ? word.confidence : 0;
            // Filter out low-confidence ink specks / border noise so blank boxes stay blank!
            if (!txt || conf < 32 || isPureNoiseToken(txt)) continue;

            const { x0, y0, x1, y1 } = word.bbox;
            const boxW = Math.max(2, (x1 - x0) / renderScale);
            const boxH = Math.max(6, (y1 - y0) / renderScale);
            const pdfX = Math.max(0, Math.min(pageWidthPts, x0 / renderScale));
            // Convert top-down canvas Y to PDF bottom-up Y
            const pdfY = Math.max(0, Math.min(pageHeightPts, pageHeightPts - y1 / renderScale));

            tokens.push({
              text: txt,
              x: Math.round(pdfX * 10) / 10,
              y: Math.round(pdfY * 10) / 10,
              width: Math.round(boxW * 10) / 10,
              height: Math.round(boxH * 10) / 10,
            });
            confSum += conf;
            confCount += 1;
          }
        }
      }
    }

    onProgress?.(1);
    return {
      tokens,
      avgConfidence: confCount > 0 ? Math.round(confSum / confCount) : 0,
      rawText: (result.data?.text || "").trim(),
    };
  };

  // Serialize access to the shared Tesseract worker to avoid race conditions on multi-PDF batches
  const next = workerQueue.then(task, task);
  workerQueue = next.catch(() => undefined);
  return next;
}
