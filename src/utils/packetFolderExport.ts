import JSZip from "jszip";

const WINDOWS_RESERVED_NAME_RE = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i;

/**
 * Produces a safe Windows/macOS/Linux filename or folder segment.
 * Removes reserved characters, control chars, trailing dots/spaces, and traversal tokens.
 */
export function sanitizePathSegment(raw: string, maxLength = 64): string {
  let cleaned = String(raw || "")
    .replace(/\.\.+/g, "_")
    .replace(/[<>:"/\\|?*\x00-\x1F\x7F]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[. ]+$/g, "");

  cleaned = cleaned.slice(0, maxLength).replace(/[. ]+$/g, "");
  if (!cleaned) return "Packet";
  const baseCheck = cleaned.split(".")[0];
  if (WINDOWS_RESERVED_NAME_RE.test(baseCheck)) {
    cleaned = `_${cleaned}`;
  }
  return cleaned;
}

/**
 * Sanitizes a filename while strictly preserving its extension (e.g. ".xlsx", ".html", ".pdf")
 * even if the stem is long.
 */
export function sanitizeFileNamePreservingExt(raw: string, maxLength = 120): string {
  const str = String(raw || "").trim();
  const dotIdx = str.lastIndexOf(".");
  if (dotIdx > 0 && dotIdx < str.length - 1) {
    const extRaw = str.slice(dotIdx).replace(/[^a-zA-Z0-9.]/g, "").slice(0, 12);
    const stemRaw = str.slice(0, dotIdx);
    if (extRaw.length >= 2) {
      const stemMax = Math.max(8, maxLength - extRaw.length);
      const safeStem = sanitizePathSegment(stemRaw, stemMax);
      return `${safeStem}${extRaw}`;
    }
  }
  return sanitizePathSegment(str, maxLength);
}

/**
 * Builds an organized subfolder name such as "4520247838 - REHANA KOUSAR".
 */
export function buildPacketFolderName(
  accountNumber: string | undefined,
  customerName: string | undefined,
  fallbackName = "Customer_Packet"
): string {
  const acc = sanitizePathSegment((accountNumber || "").replace(/\s+/g, ""), 26);
  const name = sanitizePathSegment(customerName || "", 44);
  if (accountNumber?.trim() && customerName?.trim()) {
    return sanitizePathSegment(`${acc} - ${name}`, 76);
  }
  if (customerName?.trim()) return name;
  if (accountNumber?.trim()) return acc;
  return sanitizePathSegment(fallbackName.replace(/\.[^.]+$/, ""), 56);
}

export interface PacketZipFileEntry {
  fileName: string;
  data: Uint8Array | ArrayBuffer | string;
}

/**
 * Creates verified DEFLATE-compressed DOS-compatible ZIP bytes containing `<folderName>/...`.
 * Deduplicates colliding filenames and checks ZIP PK header + non-empty payload before returning.
 */
export async function buildPacketZipBytes(
  folderName: string,
  entries: PacketZipFileEntry[]
): Promise<{ bytes: Uint8Array; zipName: string; fileCount: number }> {
  if (!Array.isArray(entries) || entries.length === 0) {
    throw new Error("No files were provided to bundle into the ZIP archive.");
  }

  const safeFolder = sanitizePathSegment(folderName, 76);
  const zip = new JSZip();
  const folder = zip.folder(safeFolder);
  if (!folder) {
    throw new Error("Could not create packet folder inside ZIP archive.");
  }

  const usedNames = new Set<string>();
  let added = 0;

  for (const entry of entries) {
    let candidate = sanitizeFileNamePreservingExt(entry.fileName, 120);
    if (usedNames.has(candidate.toLowerCase())) {
      const dotIdx = candidate.lastIndexOf(".");
      const stem = dotIdx > 0 ? candidate.slice(0, dotIdx) : candidate;
      const ext = dotIdx > 0 ? candidate.slice(dotIdx) : "";
      let counter = 2;
      while (usedNames.has(`${stem}_${counter}${ext}`.toLowerCase())) {
        counter += 1;
      }
      candidate = `${stem.slice(0, Math.max(8, 120 - ext.length - 5))}_${counter}${ext}`;
    }
    usedNames.add(candidate.toLowerCase());

    if (typeof entry.data === "string") {
      folder.file(candidate, entry.data);
    } else if (entry.data instanceof ArrayBuffer) {
      if (entry.data.byteLength === 0) {
        throw new Error(`Cannot add empty binary file "${candidate}" to ZIP archive.`);
      }
      folder.file(candidate, new Uint8Array(entry.data.slice(0)));
    } else if (entry.data instanceof Uint8Array) {
      if (entry.data.byteLength === 0) {
        throw new Error(`Cannot add empty binary file "${candidate}" to ZIP archive.`);
      }
      const copy = new Uint8Array(entry.data.byteLength);
      copy.set(entry.data);
      folder.file(candidate, copy);
    } else {
      throw new Error(`Unsupported file payload for "${candidate}".`);
    }
    added += 1;
  }

  const bytes = await zip.generateAsync({
    type: "uint8array",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
    platform: "DOS",
    mimeType: "application/zip",
  });

  if (
    !bytes ||
    bytes.byteLength < 22 ||
    bytes[0] !== 0x50 ||
    bytes[1] !== 0x4b
  ) {
    throw new Error("Generated ZIP archive failed header verification.");
  }

  return {
    bytes,
    zipName: `${safeFolder}.zip`,
    fileCount: added,
  };
}

/**
 * Browser / PWA fallback for one-click "Full Packet" folder export:
 * bundles all generated files inside a named subfolder inside a single .zip download.
 */
export async function downloadPacketZip(
  folderName: string,
  entries: PacketZipFileEntry[]
): Promise<{ fileName: string; count: number }> {
  const { bytes, zipName, fileCount } = await buildPacketZipBytes(folderName, entries);
  const blobBuffer = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(blobBuffer).set(bytes);
  const blob = new Blob([blobBuffer], { type: "application/zip" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = zipName;
  a.style.display = "none";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  // Defer Blob URL revocation so Chromium/Edge/Firefox complete reading the ZIP stream
  window.setTimeout(() => URL.revokeObjectURL(url), 15000);

  return { fileName: zipName, count: fileCount };
}
