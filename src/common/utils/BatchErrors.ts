// Informative batch notices: what failed, why, and how to fix it.
// Pure: no SharePoint, PnPjs or React dependencies.

/** One document or folder that needs attention. */
export interface IBatchIssue {
    /** File or folder name */
    name: string;
    cause: string;
    solution: string;
}

/** A notice shown to the requestor when a batch step fails or needs a fix. */
export interface IBatchNotice {
    title: string;
    /** What happened, in one or two sentences */
    summary: string;
    /** Documents or folders that need attention, each with its own cause and fix */
    issues?: IBatchIssue[];
    /** What to do next, in order */
    steps?: string[];
    /** Raw error text, for the administrator */
    detail?: string;
}

export interface IErrorExplanation {
    cause: string;
    solution: string;
    /** Raw error text, for the administrator */
    detail: string;
}

/** HTTP status of a PnPjs / fetch error, read from `status` or from "[404]" in the message. */
const statusOf = (err: unknown): number | undefined => {
    const e = err as { status?: unknown; message?: unknown } | undefined;
    if (e && typeof e.status === 'number') return e.status;
    const match = /\[(\d{3})\]/.exec(String(e && e.message !== undefined ? e.message : err));
    return match ? Number(match[1]) : undefined;
};

/** SharePoint's own error text when the response body carries one, otherwise the error message. */
export const errorDetail = (err: unknown): string => {
    const raw = String(err instanceof Error ? err.message : err);
    const sp = /"value"\s*:\s*"([^"]+)"/.exec(raw) || /"message"\s*:\s*"([^"]+)"/.exec(raw);
    const status = statusOf(err);
    const text = sp ? sp[1] : raw;
    return status && text.indexOf(`[${status}]`) === -1 ? `HTTP ${status}: ${text}` : text;
};

/**
 * Explains a SharePoint error in plain words, with the fix that matches it.
 * @param subject what the failed request was about, used in the sentences ("file", "folder", "request")
 */
export function explainSpError(err: unknown, subject: string = 'file'): IErrorExplanation {
    const status = statusOf(err);
    const detail = errorDetail(err);
    const text = detail.toLowerCase();

    if (err instanceof TypeError || text.indexOf('failed to fetch') !== -1 || text.indexOf('network') !== -1) {
        return { detail, cause: 'The connection to SharePoint was lost.', solution: 'Check your network connection, then try again.' };
    }
    if (text.indexOf('too long') !== -1 || text.indexOf('path length') !== -1) {
        return { detail, cause: `The ${subject} path is longer than SharePoint allows (400 characters).`, solution: 'Shorten the file name or the folder names above it, then select the files again.' };
    }
    if (status === 423 || text.indexOf('locked') !== -1 || text.indexOf('checked out') !== -1) {
        return { detail, cause: `The ${subject} is locked: it is checked out, or someone is editing it.`, solution: `Check the ${subject} in, or ask the person editing it to close it, then try again.` };
    }
    if (status === 404) {
        return { detail, cause: `The ${subject} was not found. It may have been moved, renamed or deleted after you selected it.`, solution: 'Refresh the library, select the files again and click Request Signature (Batch).' };
    }
    if (status === 401 || status === 403) {
        return { detail, cause: `You do not have permission to open this ${subject}.`, solution: `Ask the library owner for access to the ${subject}, or leave it out of the batch.` };
    }
    if (status === 429 || status === 503 || status === 504) {
        return { detail, cause: 'SharePoint is busy and did not answer in time.', solution: 'Wait a minute, then try again.' };
    }
    if (status === 413) {
        return { detail, cause: `The ${subject} is too large to process.`, solution: 'Reduce the PDF size (for example, compress or split it), then try again.' };
    }
    return { detail, cause: 'An unexpected error occurred.', solution: 'Try again. If it keeps failing, send the technical details below to the administrator.' };
}

// --- Batch file list hand-off (command set -> Request Signature page) ---
// The list travels in sessionStorage, not in the URL, so a batch has no size limit. Both pages are on
// the same SharePoint origin and open in the same tab, so the stored list is readable after the redirect.

const STORAGE_PREFIX = 'esign-batch:';

/** Stores the batch file list and returns its key, or undefined when sessionStorage is not available. */
export function storeBatchFileRefs(fileRefs: string[]): string | undefined {
    try {
        const key = `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;
        window.sessionStorage.setItem(STORAGE_PREFIX + key, JSON.stringify(fileRefs));
        return key;
    } catch {
        return undefined;
    }
}

/** Reads a stored batch file list; undefined when the key is unknown (other tab, or browser data cleared). */
export function readBatchFileRefs(key: string): string[] | undefined {
    try {
        const raw = window.sessionStorage.getItem(STORAGE_PREFIX + key);
        if (!raw) return undefined;
        const parsed = JSON.parse(raw);
        return Array.isArray(parsed) && parsed.length > 0 && parsed.every(r => typeof r === 'string') ? parsed as string[] : undefined;
    } catch {
        return undefined;
    }
}
