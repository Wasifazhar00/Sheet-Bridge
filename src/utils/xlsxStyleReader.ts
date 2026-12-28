import JSZip from "jszip";
import type {
  WorkbookBorderEdge,
  WorkbookCellStyle,
  WorkbookEmbeddedImage,
  WorkbookSheetPrintSetup,
  WorkbookSheetVisuals,
} from "../types";

// Standard Excel legacy indexed colors (subset of the 64-color OOXML indexed palette)
const INDEXED_COLORS: Record<number, string> = {
  0: "#000000",
  1: "#FFFFFF",
  2: "#FF0000",
  3: "#00FF00",
  4: "#0000FF",
  5: "#FFFF00",
  6: "#FF00FF",
  7: "#00FFFF",
  8: "#000000",
  9: "#FFFFFF",
  10: "#FF0000",
  11: "#00FF00",
  12: "#0000FF",
  13: "#FFFF00",
  14: "#FF00FF",
  15: "#00FFFF",
  16: "#800000",
  17: "#008000",
  18: "#000080",
  19: "#808000",
  20: "#800080",
  21: "#008080",
  22: "#C0C0C0",
  23: "#808080",
  24: "#9999FF",
  25: "#993366",
  26: "#FFFFCC",
  27: "#CCFFFF",
  28: "#660066",
  29: "#FF8080",
  30: "#0066CC",
  31: "#CCCCFF",
  40: "#00CCFF",
  41: "#CCFFFF",
  42: "#CCFFCC",
  43: "#FFFF99",
  44: "#99CCFF",
  45: "#FF99CC",
  46: "#CC99FF",
  47: "#FFCC99",
  48: "#3366FF",
  49: "#33CCCC",
  50: "#99CC00",
  51: "#FFCC00",
  52: "#FF9900",
  53: "#FF6600",
  54: "#666699",
  55: "#969696",
  56: "#003366",
  57: "#339966",
  58: "#003300",
  59: "#333300",
  60: "#993300",
  61: "#993366",
  62: "#333399",
  63: "#333333",
  64: "#000000",
};

const DEFAULT_THEME_COLORS = [
  "#FFFFFF", // lt1
  "#000000", // dk1
  "#E7E6E6", // lt2
  "#44546A", // dk2
  "#4472C4", // accent1
  "#ED7D31", // accent2
  "#A5A5A5", // accent3
  "#FFC000", // accent4
  "#5B9BD5", // accent5
  "#70AD47", // accent6
];

function applyTint(hex: string, tintStr?: string): string {
  if (!tintStr) return hex;
  const tint = parseFloat(tintStr);
  if (!Number.isFinite(tint) || tint === 0) return hex;
  const clean = hex.replace("#", "");
  if (clean.length !== 6) return hex;
  const rgb = [
    parseInt(clean.slice(0, 2), 16),
    parseInt(clean.slice(2, 4), 16),
    parseInt(clean.slice(4, 6), 16),
  ].map((c) => {
    if (tint < 0) return Math.round(c * (1 + tint));
    return Math.round(c * (1 - tint) + 255 * tint);
  });
  return (
    "#" +
    rgb
      .map((c) => Math.max(0, Math.min(255, c)).toString(16).padStart(2, "0"))
      .join("")
  );
}

function normalizeArgbToHex(rgb?: string): string | undefined {
  if (!rgb) return undefined;
  const clean = rgb.trim().replace(/^#/, "");
  if (clean.length === 8) return `#${clean.slice(2).toUpperCase()}`;
  if (clean.length === 6) return `#${clean.toUpperCase()}`;
  return undefined;
}

const attrRegexCache = new Map<string, RegExp>();

function parseAttr(tag: string, name: string): string {
  let re = attrRegexCache.get(name);
  if (!re) {
    re = new RegExp(`\\b${name}\\s*=\\s*"([^"]*)"`, "i");
    attrRegexCache.set(name, re);
  }
  const m = tag.match(re);
  return m ? m[1] : "";
}

function resolveColorTag(tag: string, themeColors: string[]): string | undefined {
  if (!tag) return undefined;
  const rgb = parseAttr(tag, "rgb");
  if (rgb) return normalizeArgbToHex(rgb);

  const theme = parseAttr(tag, "theme");
  if (theme !== "") {
    const idx = parseInt(theme, 10);
    // OOXML theme swatch order swaps 0<->1 and 2<->3 visually in some sheets; keep standard index
    const base = themeColors[idx] ?? DEFAULT_THEME_COLORS[idx];
    if (base) return applyTint(base, parseAttr(tag, "tint"));
  }

  const indexed = parseAttr(tag, "indexed");
  if (indexed !== "") {
    const idx = parseInt(indexed, 10);
    return INDEXED_COLORS[idx];
  }
  return undefined;
}

async function readThemePalette(zip: JSZip): Promise<string[]> {
  const xml = await zip.file("xl/theme/theme1.xml")?.async("string");
  if (!xml) return [...DEFAULT_THEME_COLORS];
  const clrScheme = xml.match(/<a:clrScheme\b[^>]*>([\s\S]*?)<\/a:clrScheme>/i)?.[1];
  if (!clrScheme) return [...DEFAULT_THEME_COLORS];

  const order = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];
  return order.map((key, idx) => {
    const block = clrScheme.match(new RegExp(`<a:${key}>([\\s\\S]*?)</a:${key}>`, "i"))?.[1];
    if (!block) return DEFAULT_THEME_COLORS[idx];
    const srgb = block.match(/<a:srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"/i)?.[1];
    if (srgb) return `#${srgb.toUpperCase()}`;
    const sys = block.match(/<a:sysClr\b[^>]*\blastClr="([0-9A-Fa-f]{6})"/i)?.[1];
    if (sys) return `#${sys.toUpperCase()}`;
    return DEFAULT_THEME_COLORS[idx];
  });
}

function parseStylesXml(stylesXml: string, themeColors: string[]): WorkbookCellStyle[] {
  const fonts: Partial<WorkbookCellStyle>[] = [];
  const fontsBlock = stylesXml.match(/<fonts\b[^>]*>([\s\S]*?)<\/fonts>/i)?.[1] ?? "";
  for (const fm of fontsBlock.match(/<font\b(?:[^>]*?\/>|[^>]*>[\s\S]*?<\/font>)/gi) ?? []) {
    const nameMatch = fm.match(/<name\b[^>]*\bval="([^"]*)"/i);
    const szMatch = fm.match(/<sz\b[^>]*\bval="([^"]*)"/i);
    const colorTag = fm.match(/<color\b[^>]*\/?>/i)?.[0] ?? "";
    const bold = /<b\b(?:\s+val="(?:1|true)")?\s*\/?>/i.test(fm);
    const italic = /<i\b(?:\s+val="(?:1|true)")?\s*\/?>/i.test(fm);
    const uMatch = fm.match(/<u\b([^>]*)\/?>/i);
    const underline = Boolean(uMatch && !/\bval="none"/i.test(uMatch[1] || ""));
    fonts.push({
      fontName: nameMatch?.[1],
      fontSize: szMatch ? parseFloat(szMatch[1]) : undefined,
      bold,
      italic,
      underline,
      color: resolveColorTag(colorTag, themeColors),
    });
  }

  const fills: (string | undefined)[] = [];
  const fillsBlock = stylesXml.match(/<fills\b[^>]*>([\s\S]*?)<\/fills>/i)?.[1] ?? "";
  for (const fl of fillsBlock.match(/<fill\b(?:[^>]*?\/>|[^>]*>[\s\S]*?<\/fill>)/gi) ?? []) {
    const patternTag = fl.match(/<patternFill\b[^>]*>/i)?.[0] ?? "";
    const patternType = parseAttr(patternTag, "patternType").toLowerCase();
    if (!patternType || patternType === "none" || patternType === "gray125") {
      fills.push(undefined);
      continue;
    }
    const fgTag = fl.match(/<fgColor\b[^>]*\/?>/i)?.[0] ?? "";
    fills.push(resolveColorTag(fgTag, themeColors));
  }

  interface ParsedBorders {
    top?: WorkbookBorderEdge;
    right?: WorkbookBorderEdge;
    bottom?: WorkbookBorderEdge;
    left?: WorkbookBorderEdge;
  }
  const borders: ParsedBorders[] = [];
  const bordersBlock = stylesXml.match(/<borders\b[^>]*>([\s\S]*?)<\/borders>/i)?.[1] ?? "";
  const parseEdge = (block: string, side: string): WorkbookBorderEdge | undefined => {
    const sideMatch = block.match(new RegExp(`<${side}\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${side}>)`, "i"));
    if (!sideMatch) return undefined;
    const style = parseAttr(sideMatch[1], "style");
    if (!style || style === "none") return undefined;
    const colorTag = sideMatch[2]?.match(/<color\b[^>]*\/?>/i)?.[0] ?? "";
    return {
      style,
      color: resolveColorTag(colorTag, themeColors) || "#334155",
    };
  };
  for (const br of bordersBlock.match(/<border\b(?:[^>]*?\/>|[^>]*>[\s\S]*?<\/border>)/gi) ?? []) {
    borders.push({
      top: parseEdge(br, "top"),
      right: parseEdge(br, "right"),
      bottom: parseEdge(br, "bottom"),
      left: parseEdge(br, "left"),
    });
  }

  // Parse <cellStyleXfs> so <cellXfs xfId="..."> inherits base alignment/wrapText/fonts cleanly
  const styleXfsBlock = stylesXml.match(/<cellStyleXfs\b[^>]*>([\s\S]*?)<\/cellStyleXfs>/i)?.[1] ?? "";
  const styleXfs: { fontId?: number; fillId?: number; borderId?: number; align?: WorkbookCellStyle["align"]; verticalAlign?: WorkbookCellStyle["verticalAlign"]; wrapText?: boolean }[] = [];
  const xfRe = /<xf\b([^>]*?)(?:\/>|>([\s\S]*?)<\/xf>)/gi;
  let sxm: RegExpExecArray | null;
  while ((sxm = xfRe.exec(styleXfsBlock)) !== null) {
    const attrs = sxm[1];
    const inner = sxm[2] || "";
    const alignTag = inner.match(/<alignment\b[^>]*\/?>/i)?.[0] ?? "";
    const horiz = parseAttr(alignTag, "horizontal").toLowerCase();
    const vert = parseAttr(alignTag, "vertical").toLowerCase();
    const wrapAttr = parseAttr(alignTag, "wrapText").toLowerCase();
    styleXfs.push({
      fontId: parseAttr(attrs, "fontId") ? parseInt(parseAttr(attrs, "fontId"), 10) : undefined,
      fillId: parseAttr(attrs, "fillId") ? parseInt(parseAttr(attrs, "fillId"), 10) : undefined,
      borderId: parseAttr(attrs, "borderId") ? parseInt(parseAttr(attrs, "borderId"), 10) : undefined,
      align:
        horiz === "center" || horiz === "centercontinuous"
          ? "center"
          : horiz === "right"
          ? "right"
          : horiz === "left"
          ? "left"
          : undefined,
      verticalAlign:
        vert === "top" ? "top" : vert === "bottom" ? "bottom" : vert === "center" ? "middle" : undefined,
      wrapText: wrapAttr !== "" ? wrapAttr === "1" || wrapAttr === "true" : undefined,
    });
  }

  const cellXfsBlock = stylesXml.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/i)?.[1] ?? "";
  const xfs: WorkbookCellStyle[] = [];
  xfRe.lastIndex = 0;
  let xm: RegExpExecArray | null;
  while ((xm = xfRe.exec(cellXfsBlock)) !== null) {
    const attrs = xm[1];
    const inner = xm[2] || "";
    const xfIdAttr = parseAttr(attrs, "xfId");
    const baseXf = xfIdAttr !== "" ? styleXfs[parseInt(xfIdAttr, 10)] : undefined;

    const fontId = parseInt(parseAttr(attrs, "fontId") || String(baseXf?.fontId ?? 0), 10);
    const fillId = parseInt(parseAttr(attrs, "fillId") || String(baseXf?.fillId ?? 0), 10);
    const borderId = parseInt(parseAttr(attrs, "borderId") || String(baseXf?.borderId ?? 0), 10);

    const font = fonts[fontId] ?? {};
    const fill = fills[fillId];
    const border = borders[borderId] ?? {};

    const alignTag = inner.match(/<alignment\b[^>]*\/?>/i)?.[0] ?? "";
    const horiz = parseAttr(alignTag, "horizontal").toLowerCase();
    const vert = parseAttr(alignTag, "vertical").toLowerCase();
    const wrapAttr = parseAttr(alignTag, "wrapText").toLowerCase();
    const wrap =
      wrapAttr !== ""
        ? wrapAttr === "1" || wrapAttr === "true"
        : Boolean(baseXf?.wrapText);

    const align: WorkbookCellStyle["align"] =
      horiz === "center" || horiz === "centercontinuous"
        ? "center"
        : horiz === "right"
        ? "right"
        : horiz === "left"
        ? "left"
        : baseXf?.align;

    const verticalAlign: WorkbookCellStyle["verticalAlign"] =
      vert === "top"
        ? "top"
        : vert === "bottom"
        ? "bottom"
        : vert === "center"
        ? "middle"
        : baseXf?.verticalAlign;

    xfs.push({
      fontName: font.fontName,
      fontSize: font.fontSize,
      bold: font.bold,
      italic: font.italic,
      underline: font.underline,
      color: font.color,
      fillColor: fill,
      align,
      verticalAlign,
      wrapText: wrap,
      borderTop: border.top,
      borderRight: border.right,
      borderBottom: border.bottom,
      borderLeft: border.left,
    });
  }
  return xfs;
}

function uint8ToBase64(bytes: Uint8Array): string {
  let binary = "";
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

function guessImageMime(path: string): string {
  const lower = path.toLowerCase();
  if (lower.endsWith(".jpg") || lower.endsWith(".jpeg")) return "image/jpeg";
  if (lower.endsWith(".gif")) return "image/gif";
  if (lower.endsWith(".svg")) return "image/svg+xml";
  if (lower.endsWith(".webp")) return "image/webp";
  return "image/png";
}

function resolveZipRelTarget(baseXmlPath: string, rawTarget: string): string {
  const clean = rawTarget.replace(/^\/+/, "");
  if (clean.startsWith("xl/")) return clean;
  const baseDirParts = baseXmlPath.split("/").slice(0, -1);
  for (const part of clean.split("/")) {
    if (!part || part === ".") continue;
    if (part === "..") baseDirParts.pop();
    else baseDirParts.push(part);
  }
  return baseDirParts.join("/");
}

async function readSheetEmbeddedImages(zip: JSZip, sheetXmlPath: string): Promise<WorkbookEmbeddedImage[]> {
  const parts = sheetXmlPath.split("/");
  const fileName = parts.pop() || "";
  const sheetRelsPath = [...parts, "_rels", `${fileName}.rels`].join("/");
  const sheetRelsXml = await zip.file(sheetRelsPath)?.async("string");
  if (!sheetRelsXml) return [];

  const drawingTargets: string[] = [];
  for (const relTag of sheetRelsXml.match(/<Relationship\b[^>]*\/?>/gi) ?? []) {
    const type = parseAttr(relTag, "Type");
    if (!/\/drawing$/i.test(type)) continue;
    const target = parseAttr(relTag, "Target");
    if (target) drawingTargets.push(resolveZipRelTarget(sheetXmlPath, target));
  }
  if (drawingTargets.length === 0) return [];

  const images: WorkbookEmbeddedImage[] = [];

  for (const drawingPath of drawingTargets) {
    const drawingXml = await zip.file(drawingPath)?.async("string");
    if (!drawingXml) continue;

    const dParts = drawingPath.split("/");
    const dFile = dParts.pop() || "";
    const drawingRelsPath = [...dParts, "_rels", `${dFile}.rels`].join("/");
    const drawingRelsXml = await zip.file(drawingRelsPath)?.async("string");
    if (!drawingRelsXml) continue;

    const rIdToMedia = new Map<string, string>();
    for (const relTag of drawingRelsXml.match(/<Relationship\b[^>]*\/?>/gi) ?? []) {
      const id = parseAttr(relTag, "Id");
      const target = parseAttr(relTag, "Target");
      if (id && target) {
        rIdToMedia.set(id, resolveZipRelTarget(drawingPath, target));
      }
    }

    const anchors =
      drawingXml.match(/<xdr:(?:twoCellAnchor|oneCellAnchor)\b[^>]*>[\s\S]*?<\/xdr:(?:twoCellAnchor|oneCellAnchor)>/gi) ?? [];

    for (let idx = 0; idx < anchors.length; idx++) {
      const block = anchors[idx];
      const blip = block.match(/<a:blip\b[^>]*\/?>/i)?.[0];
      if (!blip) continue;
      const embedId = parseAttr(blip, "r:embed");
      const mediaPath = rIdToMedia.get(embedId);
      if (!mediaPath) continue;

      const mediaFile = zip.file(mediaPath);
      if (!mediaFile) continue;

      try {
        const bytes = await mediaFile.async("uint8array");
        const mime = guessImageMime(mediaPath);
        const dataUrl = `data:${mime};base64,${uint8ToBase64(bytes)}`;

        const fromCol = parseInt(block.match(/<xdr:from>[\s\S]*?<xdr:col>(\d+)<\/xdr:col>/i)?.[1] ?? "0", 10);
        const fromRow = parseInt(block.match(/<xdr:from>[\s\S]*?<xdr:row>(\d+)<\/xdr:row>/i)?.[1] ?? "0", 10);
        const toColStr = block.match(/<xdr:to>[\s\S]*?<xdr:col>(\d+)<\/xdr:col>/i)?.[1];
        const toRowStr = block.match(/<xdr:to>[\s\S]*?<xdr:row>(\d+)<\/xdr:row>/i)?.[1];
        const extMatch = block.match(/<xdr:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/i);

        // 1px ≈ 9525 EMU
        const widthPx = extMatch ? Math.max(24, Math.min(340, Math.round(parseInt(extMatch[1], 10) / 9525))) : undefined;
        const heightPx = extMatch ? Math.max(20, Math.min(180, Math.round(parseInt(extMatch[2], 10) / 9525))) : undefined;

        images.push({
          id: `img-${idx}-${embedId}`,
          fromRow,
          fromCol,
          toRow: toRowStr ? parseInt(toRowStr, 10) : undefined,
          toCol: toColStr ? parseInt(toColStr, 10) : undefined,
          widthPx,
          heightPx,
          dataUrl,
        });
      } catch {
        // Ignore unreadable image entries gracefully
      }
    }
  }

  return images;
}

function hasAnyVisualStyling(style: WorkbookCellStyle): boolean {
  return Boolean(
    style.fillColor ||
      style.bold ||
      style.italic ||
      style.wrapText ||
      style.borderTop ||
      style.borderRight ||
      style.borderBottom ||
      style.borderLeft ||
      style.align ||
      style.verticalAlign ||
      (style.fontSize && style.fontSize > 0) ||
      (style.color && style.color !== "#000000")
  );
}

function paperSizeCodeToStandard(code?: number): "A4" | "Letter" | "Legal" {
  if (code === 1) return "Letter";
  if (code === 5) return "Legal";
  return "A4";
}

function decodeBasicXmlEntities(text: string): string {
  return text
    .replace(/&#x([0-9a-f]+);/gi, (_m, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&apos;/g, "'")
    .replace(/&quot;/g, '"')
    .replace(/&gt;/g, ">")
    .replace(/&lt;/g, "<")
    .replace(/&amp;/g, "&");
}

function parseSheetPrintSetup(
  sheetXml: string,
  printAreasList?: string[]
): WorkbookSheetPrintSetup | undefined {
  const pageSetupTag = sheetXml.match(/<pageSetup\b[^>]*\/?>/i)?.[0] ?? "";
  const pageMarginsTag = sheetXml.match(/<pageMargins\b[^>]*\/?>/i)?.[0] ?? "";
  const pageSetUpPrTag = sheetXml.match(/<pageSetUpPr\b[^>]*\/?>/i)?.[0] ?? "";
  const printOptionsTag = sheetXml.match(/<printOptions\b[^>]*\/?>/i)?.[0] ?? "";
  const sheetViewTag = sheetXml.match(/<sheetView\b[^>]*\/?>/i)?.[0] ?? "";
  const rowBreaksBlock = sheetXml.match(/<rowBreaks\b[^>]*>([\s\S]*?)<\/rowBreaks>/i)?.[1] ?? "";
  const rowBreaks: number[] = [];
  if (rowBreaksBlock) {
    const brkRe = /<brk\b([^>]*)\/?>/gi;
    let bm: RegExpExecArray | null;
    while ((bm = brkRe.exec(rowBreaksBlock)) !== null) {
      const id = parseInt(parseAttr(bm[1], "id") || "0", 10);
      if (Number.isFinite(id) && id > 0) {
        // OpenXML <brk id="N"/> places a page break AFTER 1-based row N (0-based N-1)
        rowBreaks.push(id - 1);
      }
    }
  }
  const uniqueRowBreaks = Array.from(new Set(rowBreaks)).sort((a, b) => a - b);
  const printArea = printAreasList && printAreasList.length > 0 ? printAreasList[0] : undefined;

  if (
    !pageSetupTag &&
    !pageMarginsTag &&
    !pageSetUpPrTag &&
    !printOptionsTag &&
    !printArea &&
    uniqueRowBreaks.length === 0
  ) {
    return undefined;
  }

  const rawPaperCode = parseInt(parseAttr(pageSetupTag, "paperSize") || "", 10);
  const paperSizeCode = Number.isFinite(rawPaperCode) && rawPaperCode > 0 ? rawPaperCode : undefined;
  const rawOrientation = parseAttr(pageSetupTag, "orientation").toLowerCase();
  const orientation: "portrait" | "landscape" | undefined =
    rawOrientation === "landscape"
      ? "landscape"
      : rawOrientation === "portrait"
      ? "portrait"
      : undefined;

  const rawScale = parseInt(parseAttr(pageSetupTag, "scale") || "", 10);
  const scale = Number.isFinite(rawScale) && rawScale > 0 ? rawScale : undefined;
  const fitToPageAttr = parseAttr(pageSetUpPrTag, "fitToPage");
  const fitToPage = fitToPageAttr === "1" || fitToPageAttr.toLowerCase() === "true";

  const rawFitW = parseInt(parseAttr(pageSetupTag, "fitToWidth") || "", 10);
  const rawFitH = parseInt(parseAttr(pageSetupTag, "fitToHeight") || "", 10);
  const fitToWidth = Number.isFinite(rawFitW) && rawFitW >= 0 ? rawFitW : undefined;
  const fitToHeight = Number.isFinite(rawFitH) && rawFitH >= 0 ? rawFitH : undefined;

  const parseMargin = (attr: string, fallback: number): number => {
    const val = parseFloat(parseAttr(pageMarginsTag, attr));
    return Number.isFinite(val) && val >= 0 ? Math.round(val * 1000) / 1000 : fallback;
  };

  const marginsIn = pageMarginsTag
    ? {
        left: parseMargin("left", 0.5),
        right: parseMargin("right", 0.5),
        top: parseMargin("top", 0.5),
        bottom: parseMargin("bottom", 0.5),
        header: parseMargin("header", 0.25),
        footer: parseMargin("footer", 0.25),
      }
    : undefined;

  const hCenter = parseAttr(printOptionsTag, "horizontalCentered");
  const vCenter = parseAttr(printOptionsTag, "verticalCentered");
  const poGrid = parseAttr(printOptionsTag, "gridLines");
  const svGrid = parseAttr(sheetViewTag, "showGridLines");

  const showGridlines =
    poGrid !== ""
      ? poGrid === "1" || poGrid.toLowerCase() === "true"
      : svGrid !== ""
      ? svGrid === "1" || svGrid.toLowerCase() === "true"
      : undefined;

  return {
    paperSizeCode,
    paperSize: paperSizeCodeToStandard(paperSizeCode),
    orientation,
    scale,
    fitToPage: fitToPage || undefined,
    fitToWidth,
    fitToHeight,
    marginsIn,
    horizontalCentered: hCenter === "1" || hCenter.toLowerCase() === "true" ? true : undefined,
    verticalCentered: vCenter === "1" || vCenter.toLowerCase() === "true" ? true : undefined,
    showGridlines,
    printArea,
    printAreas: printAreasList && printAreasList.length > 0 ? printAreasList : undefined,
    rowBreaks: uniqueRowBreaks.length > 0 ? uniqueRowBreaks : undefined,
  };
}

async function readPrintAreasBySheet(
  zip: JSZip,
  sheets: { name: string; xmlPath: string }[]
): Promise<Map<string, string[]>> {
  const map = new Map<string, string[]>();
  const wbXml = await zip.file("xl/workbook.xml")?.async("string");
  if (!wbXml) return map;

  // Read true workbook.xml sheet order so localSheetId always matches even with hidden/filtered sheets
  const orderedSheetNames: string[] = [];
  const sheetTagRe = /<sheet\b([^>]*)\/?>/gi;
  let sm: RegExpExecArray | null;
  while ((sm = sheetTagRe.exec(wbXml)) !== null) {
    const nm = decodeBasicXmlEntities(parseAttr(sm[1], "name"));
    if (nm) orderedSheetNames.push(nm);
  }
  const fallbackNames = orderedSheetNames.length > 0 ? orderedSheetNames : sheets.map((s) => s.name);

  const definedNames = wbXml.match(/<definedName\b[^>]*>[\s\S]*?<\/definedName>/gi) ?? [];
  for (const tag of definedNames) {
    const openTag = tag.match(/<definedName\b([^>]*)>/i)?.[1] ?? "";
    const nameAttr = parseAttr(openTag, "name");
    if (nameAttr !== "_xlnm.Print_Area") continue;

    const rawInner = tag
      .replace(/^<definedName\b[^>]*>/i, "")
      .replace(/<\/definedName>$/i, "")
      .trim();
    if (!rawInner) continue;
    const inner = decodeBasicXmlEntities(rawInner);

    const localIdxStr = parseAttr(openTag, "localSheetId");
    const localIdx = localIdxStr !== "" ? parseInt(localIdxStr, 10) : NaN;
    const localSheetName = Number.isFinite(localIdx) ? fallbackNames[localIdx] : undefined;

    for (const segRaw of inner.split(",")) {
      const seg = segRaw.trim();
      if (!seg) continue;
      const bangIdx = seg.lastIndexOf("!");
      const rangePart = (bangIdx >= 0 ? seg.slice(bangIdx + 1) : seg)
        .replace(/\$/g, "")
        .trim()
        .toUpperCase();
      if (!/^[A-Z]+\d+:[A-Z]+\d+$/.test(rangePart)) continue;

      const sheetName =
        localSheetName ||
        (bangIdx >= 0
          ? seg
              .slice(0, bangIdx)
              .replace(/^'|'$/g, "")
              .replace(/''/g, "'")
              .trim()
          : "");
      if (!sheetName) continue;
      const existing = map.get(sheetName) || [];
      if (!existing.includes(rangePart)) existing.push(rangePart);
      map.set(sheetName, existing);
    }
  }
  return map;
}

const workbookVisualsCache = new WeakMap<
  ArrayBuffer,
  Map<string, Promise<Record<string, WorkbookSheetVisuals>>>
>();

/**
 * Extracts genuine OpenXML worksheet visual fidelity (borders, fills, fonts, alignments,
 * exact column widths, row heights, embedded logos/drawings, and exact Excel print setup)
 * read-only from the .xlsx zip. Cached per immutable sourceBuffer + sheet list.
 */
export async function extractWorkbookVisuals(
  sourceBuffer: ArrayBuffer,
  sheets: { name: string; xmlPath: string }[]
): Promise<Record<string, WorkbookSheetVisuals>> {
  const sig = sheets.map((s) => `${s.name}\0${s.xmlPath}`).join("|");
  let perSig = workbookVisualsCache.get(sourceBuffer);
  if (!perSig) {
    perSig = new Map();
    workbookVisualsCache.set(sourceBuffer, perSig);
  }
  const cached = perSig.get(sig);
  if (cached) return cached;

  const workPromise = extractWorkbookVisualsUncached(sourceBuffer, sheets).catch((err) => {
    perSig?.delete(sig);
    throw err;
  });
  perSig.set(sig, workPromise);
  return workPromise;
}

async function extractWorkbookVisualsUncached(
  sourceBuffer: ArrayBuffer,
  sheets: { name: string; xmlPath: string }[]
): Promise<Record<string, WorkbookSheetVisuals>> {
  const result: Record<string, WorkbookSheetVisuals> = {};
  const zip = await JSZip.loadAsync(sourceBuffer.slice(0));
  const themeColors = await readThemePalette(zip);
  const stylesXml = await zip.file("xl/styles.xml")?.async("string");
  const xfs = stylesXml ? parseStylesXml(stylesXml, themeColors) : [];
  const printAreas = await readPrintAreasBySheet(zip, sheets);

  for (const sheet of sheets) {
    const sheetXml = await zip.file(sheet.xmlPath)?.async("string");
    if (!sheetXml) continue;

    const colWidthsChars: Record<number, number> = {};
    const rowHeightsPt: Record<number, number> = {};
    const hiddenCols: number[] = [];
    const hiddenRows: number[] = [];
    const cellStyleByAddr: Record<string, WorkbookCellStyle> = {};

    const formatPr = sheetXml.match(/<sheetFormatPr\b[^>]*\/?>/i)?.[0] ?? "";
    const defRowH = parseFloat(parseAttr(formatPr, "defaultRowHeight"));
    let defColW = parseFloat(parseAttr(formatPr, "defaultColWidth"));
    if (!Number.isFinite(defColW) || defColW <= 0) {
      const baseColW = parseFloat(parseAttr(formatPr, "baseColWidth"));
      if (Number.isFinite(baseColW) && baseColW > 0) {
        defColW = Math.round((baseColW + 0.71) * 10) / 10;
      }
    }

    const colRe = /<col\b[^>]*\/?>/gi;
    let cm: RegExpExecArray | null;
    while ((cm = colRe.exec(sheetXml)) !== null) {
      const min = parseInt(parseAttr(cm[0], "min") || "0", 10);
      const max = parseInt(parseAttr(cm[0], "max") || "0", 10);
      const width = parseFloat(parseAttr(cm[0], "width") || "0");
      const hiddenAttr = parseAttr(cm[0], "hidden");
      const isHidden = hiddenAttr === "1" || hiddenAttr.toLowerCase() === "true";
      if (min > 0 && max >= min) {
        // Guard against full-sheet Excel default <col min="1" max="16384"/> rules without capping legitimate wide sheets
        const isWholeSheetDefault = max - min >= 2000;
        if (isWholeSheetDefault && width > 0 && !Number.isFinite(defColW)) {
          defColW = Math.round(width * 10) / 10;
        }
        const endCol = isWholeSheetDefault ? Math.min(max - 1, min - 1 + 256) : Math.min(max - 1, 4096);
        for (let c = min - 1; c <= endCol; c++) {
          if (width > 0) colWidthsChars[c] = Math.round(width * 10) / 10;
          if (isHidden) hiddenCols.push(c);
        }
      }
    }

    const rowRe = /<row\b([^>]*)>/gi;
    let rm: RegExpExecArray | null;
    while ((rm = rowRe.exec(sheetXml)) !== null) {
      const rNum = parseInt(parseAttr(rm[1], "r") || "0", 10);
      const ht = parseFloat(parseAttr(rm[1], "ht") || "0");
      const hiddenAttr = parseAttr(rm[1], "hidden");
      const isHidden = hiddenAttr === "1" || hiddenAttr.toLowerCase() === "true";
      if (rNum > 0) {
        if (ht > 0) rowHeightsPt[rNum - 1] = Math.round(ht * 10) / 10;
        if (isHidden) hiddenRows.push(rNum - 1);
      }
    }

    if (xfs.length > 0) {
      const cellRe = /<c\b([^>]*)\br="([A-Z]+\d+)"([^>]*)>/gi;
      let cellM: RegExpExecArray | null;
      while ((cellM = cellRe.exec(sheetXml)) !== null) {
        const allAttrs = `${cellM[1]} ${cellM[3]}`;
        const sIdx = parseInt(parseAttr(allAttrs, "s") || "-1", 10);
        if (sIdx >= 0 && xfs[sIdx] && hasAnyVisualStyling(xfs[sIdx])) {
          cellStyleByAddr[cellM[2].toUpperCase()] = xfs[sIdx];
        }
      }
    }

    const images = await readSheetEmbeddedImages(zip, sheet.xmlPath);
    const printSetup = parseSheetPrintSetup(sheetXml, printAreas.get(sheet.name));

    result[sheet.name] = {
      colWidthsChars,
      rowHeightsPt,
      cellStyleByAddr,
      images,
      hiddenCols: hiddenCols.length > 0 ? hiddenCols : undefined,
      hiddenRows: hiddenRows.length > 0 ? hiddenRows : undefined,
      defaultRowHeightPt: Number.isFinite(defRowH) && defRowH > 0 ? defRowH : undefined,
      defaultColWidthChars: Number.isFinite(defColW) && defColW > 0 ? defColW : undefined,
      printSetup,
    };
  }

  return result;
}
