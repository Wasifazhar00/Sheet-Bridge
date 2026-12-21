import type { PortableBackup } from "../types";

/**
 * Computes a deterministic SHA-256 hex digest of backup payload content (excluding the checksum field)
 * so operators can verify backup integrity before restoring.
 */
export async function computeBackupChecksum(
  backupWithoutChecksum: Omit<PortableBackup, "checksum">
): Promise<string> {
  const canonical = JSON.stringify({
    app: backupWithoutChecksum.app,
    version: backupWithoutChecksum.version,
    exportedAt: backupWithoutChecksum.exportedAt,
    templates: backupWithoutChecksum.templates,
    rows: backupWithoutChecksum.rows,
    rawLogs: backupWithoutChecksum.rawLogs,
    learnedRules: backupWithoutChecksum.learnedRules,
    activityLog: backupWithoutChecksum.activityLog ?? [],
    activeTemplateId: backupWithoutChecksum.activeTemplateId,
  });

  const subtle = typeof globalThis !== "undefined" ? globalThis.crypto?.subtle : undefined;
  if (subtle) {
    const data = new TextEncoder().encode(canonical);
    const hashBuf = await subtle.digest("SHA-256", data);
    return Array.from(new Uint8Array(hashBuf))
      .map((b) => b.toString(16).padStart(2, "0"))
      .join("");
  }

  // Fallback deterministic FNV-1a hex checksum for non-secure contexts
  let h = 2166136261;
  for (let i = 0; i < canonical.length; i++) {
    h ^= canonical.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return `fnv-${(h >>> 0).toString(16).padStart(8, "0")}`;
}

export async function verifyBackupChecksum(
  backup: PortableBackup
): Promise<{ valid: boolean; reason?: string }> {
  if (!backup.checksum) {
    return { valid: true, reason: "Legacy backup without checksum" };
  }
  const { checksum, ...rest } = backup;
  const computed = await computeBackupChecksum(rest);
  if (computed !== checksum) {
    return {
      valid: false,
      reason: "Backup integrity check failed — the file may be corrupted or modified. Restore blocked to protect existing data.",
    };
  }
  return { valid: true };
}
