import { LIST_FINANCE_PATHS } from "../constants";

/**
 * Normalize a path for Finance-location comparison: lowercase, decode percent-encoding
 * defensively (malformed input falls back to the raw string instead of throwing), and treat
 * query-string plus-encoding ('+') as a space.
 */
function normalizeFinancePath(path: string): string {
  const plusToSpace = path.replace(/\+/g, " ");
  let decoded: string;
  try {
    decoded = decodeURIComponent(plusToSpace);
  } catch {
    decoded = plusToSpace;
  }
  return decoded.toLowerCase();
}

/**
 * Returns true when the given server-relative/document path points at a Finance-gated library
 * (any entry of LIST_FINANCE_PATHS), including its sub-folders. Robust to literal spaces, '%20'
 * and '+' encodings of the "Corporate Finance" space. Prefix match, same semantics as the former
 * `indexOf(financePath) === 0` check. Dependency-free so both the command set and webpart can use it.
 */
export function isFinancePath(candidatePath: string): boolean {
  if (!candidatePath) return false;
  const candidate = normalizeFinancePath(candidatePath);
  return LIST_FINANCE_PATHS.some(financePath => candidate.indexOf(normalizeFinancePath(financePath)) === 0);
}

export function dataURLToBlob(dataURL: string): Blob {
  const parts = dataURL.split(",");
  const byteString = atob(parts[1]);
  const mimeString = parts[0].match(/:(.*?);/)?.[1] || "image/png";
  const ab = new ArrayBuffer(byteString.length);
  const ia = new Uint8Array(ab);
  for (let i = 0; i < byteString.length; i++) {
    ia[i] = byteString.charCodeAt(i);
  }
  return new Blob([ab], { type: mimeString });
}

export function sanitizeApproverName(displayName: string): string {
  if (!displayName) return "";
  return displayName.replace(/\s*\(.*?\)\s*/g, '').trim();
}

export function getEncodedFolderUrl(fileRef: string, origin: string): string {
  if (!fileRef) return "";

  const lastSlashIndex = fileRef.lastIndexOf('/');
  const folderPath = lastSlashIndex > -1 ? fileRef.substring(0, lastSlashIndex) : "";

  if (!folderPath) return "";

  const encodedFolder = folderPath.split('/').map((s: string) => encodeURIComponent(s)).join('/');
  return origin + encodedFolder;
}

export function formatBadgeNumber(badge: string): string {
  if (!badge) return "";
  return badge.toUpperCase().startsWith("U") ? badge.substring(1) : badge;
}

/**
 * Generate a RFC-4122 v4 UUID. Uses crypto.randomUUID when available, otherwise a getRandomValues
 * fallback so the batch still gets a unique BatchId in older runtimes.
 */
export const generateBatchId = (): string => {
    const c = (typeof crypto !== 'undefined') ? crypto : undefined;
    if (c && typeof c.randomUUID === 'function') {
        return c.randomUUID();
    }
    // Fallback UUID v4
    const bytes = new Uint8Array(16);
    if (c && typeof c.getRandomValues === 'function') {
        c.getRandomValues(bytes);
    } else {
        for (let i = 0; i < 16; i++) bytes[i] = Math.floor(Math.random() * 256);
    }
    bytes[6] = (bytes[6] & 0x0f) | 0x40;
    bytes[8] = (bytes[8] & 0x3f) | 0x80;
    const hex = Array.from(bytes, b => b.toString(16).padStart(2, '0'));
    return `${hex[0]}${hex[1]}${hex[2]}${hex[3]}-${hex[4]}${hex[5]}-${hex[6]}${hex[7]}-${hex[8]}${hex[9]}-${hex[10]}${hex[11]}${hex[12]}${hex[13]}${hex[14]}${hex[15]}`;
};
