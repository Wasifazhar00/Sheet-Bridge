import JSZip from "jszip";

/**
 * Produces a safe Windows/macOS/Linux filename or folder segment.
 * Removes reserved characters, control chars, trailing dots/spaces, and traversal tokens.
 */
export function sanitizePathSegment(raw: string, maxLength = 64): string {
  const cleaned = String(raw || "")
    .replace(/\.\.+/g, "_")
    .replace(/[<>:"/\\|?*\x00-\x1F]/g, " ")
    .replace(/\s+/g, " ")
    .trim()
    .replace(/[. ]+$/g, "");

  const clipped = cleaned.slice(0, maxLength).replace(/[. ]+$/g, "");
  return clipped || "Packet";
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
  data: Uint8Array | string;
}

/**
 * Browser / PWA fallback for one-click "Full Packet" folder export:
 * bundles all generated files inside a named subfolder inside a single .zip download.
 */
export async function downloadPacketZip(
  folderName: string,
  entries: PacketZipFileEntry[]
): Promise<{ fileName: string; count: number }> {
  const safeFolder = sanitizePathSegment(folderName, 76);
  const zip = new JSZip();
  const folder = zip.folder(safeFolder);
  if (!folder) {
    throw new Error("Could not create packet folder inside ZIP archive.");
  }

  for (const entry of entries) {
    const safeName = sanitizePathSegment(entry.fileName, 120);
    folder.file(safeName, entry.data);
  }

  const blob = await zip.generateAsync({ type: "blob" });
  const zipName = `${safeFolder}.zip`;
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = zipName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);

  return { fileName: zipName, count: entries.length };
}
