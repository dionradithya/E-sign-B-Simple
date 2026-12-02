// Pure helpers for the approver batch tab strip.
// No SharePoint, PnPjs, or React imports: everything here can be tested in isolation.

import {
    IBatchProcess,
    IBatchSummary,
    IBatchTab,
    IBatchTabView,
    IBatchTaskRow,
    ITabRuntime,
    ITabStatusInput,
    ITabWorkView,
    TabStatus
} from '../models/IBatchTabs';

const PENDING_STATUS = 'Pending';
const DEFAULT_FILE_NAME = 'Document';

/** Escapes a value for use inside a single-quoted OData string literal (' → ''). */
export function escapeODataString(value: string): string {
    return (value || '').replace(/'/g, "''");
}

/** Splits items into consecutive groups of at most `size` items. */
export function chunk<T>(items: T[], size: number): T[][] {
    const step = Math.max(1, Math.floor(size));
    const result: T[][] = [];
    for (let i = 0; i < items.length; i += step) {
        result.push(items.slice(i, i + step));
    }
    return result;
}

/** Returns the last path segment of a server-relative URL, or "Document" when empty. */
export function fileNameFromRef(fileRef: string | undefined): string {
    if (!fileRef) return DEFAULT_FILE_NAME;
    const segments = fileRef.split('/').filter(s => s.length > 0);
    return segments.length > 0 ? segments[segments.length - 1] : DEFAULT_FILE_NAME;
}

/** True when task `a` should be preferred over task `b` (earliest Created, then lower Id). */
function isEarlierTask(a: IBatchTaskRow, b: IBatchTaskRow): boolean {
    const ta = Date.parse(a.Created);
    const tb = Date.parse(b.Created);
    if (!isNaN(ta) && !isNaN(tb) && ta !== tb) return ta < tb;
    return a.Id < b.Id;
}

/**
 * True when task `a` should be shown instead of task `b` for the same process:
 * a Pending task beats a non-Pending one; among Pending tasks the earliest wins,
 * among non-Pending tasks the latest wins (the user's most recent action).
 */
function isPreferredTask(a: IBatchTaskRow, b: IBatchTaskRow): boolean {
    const aPending = a.Status === PENDING_STATUS;
    const bPending = b.Status === PENDING_STATUS;
    if (aPending !== bPending) return aPending;
    return aPending ? isEarlierTask(a, b) : isEarlierTask(b, a);
}

/** Initial tab status from the task status at discovery. */
function initialTabStatus(taskStatus: string): TabStatus {
    return taskStatus === PENDING_STATUS ? 'Pending' : mapTaskStatusToTabStatus(taskStatus);
}

/**
 * Builds one tab per process that has at least one task of the user, whatever the task or
 * process status, so documents already Approved, Rejected, or Canceled stay visible.
 * Per process a Pending task is preferred (earliest first), else the latest task;
 * the entry task always wins for its own process. Tabs are ordered by process Id.
 */
export function buildBatchTabs(processes: IBatchProcess[], tasks: IBatchTaskRow[], entryTaskId: number): IBatchTab[] {
    const processById = new Map<number, IBatchProcess>();
    processes.forEach(p => processById.set(p.Id, p));

    const chosen = new Map<number, IBatchTaskRow>();
    tasks.forEach(t => {
        if (!processById.has(t.ProcessId)) return;
        const current = chosen.get(t.ProcessId);
        if (!current || isPreferredTask(t, current)) chosen.set(t.ProcessId, t);
    });

    // The entry task replaces whichever task was chosen for its own process.
    const entryTask = tasks.find(t => t.Id === entryTaskId);
    if (entryTask && processById.has(entryTask.ProcessId)) {
        chosen.set(entryTask.ProcessId, entryTask);
    }

    const processIds = Array.from(chosen.keys()).sort((a, b) => a - b);
    return processIds.map((processId, index) => {
        const process = processById.get(processId) as IBatchProcess;
        const task = chosen.get(processId) as IBatchTaskRow;
        return {
            taskId: task.Id,
            processId,
            processTitle: process.Title,
            fileRef: process.FileRef0,
            fileName: fileNameFromRef(process.FileRef0),
            position: index + 1,
            status: initialTabStatus(task.Status),
            taskStatus: task.Status,
            isDirty: false
        };
    });
}

/** Copies the listed keys from state (including undefined values) for a snapshot. */
export function pickDocState<T extends object>(state: T, keys: readonly (keyof T)[]): Partial<T> {
    const result: Partial<T> = {};
    keys.forEach(key => {
        result[key] = state[key];
    });
    return result;
}

/** Returns a new state where every key in the snapshot replaces the state value. */
export function mergeDocState<T extends object>(state: T, snapshot: Partial<T>): T {
    return { ...state, ...snapshot };
}

/** Returns the first `max` characters plus "…" when the file name is longer than `max`. */
export function truncateFileName(fileName: string, max: number = 40): string {
    const name = fileName || '';
    return name.length > max ? `${name.slice(0, max)}…` : name;
}

export function formatTabLabel(position: number, fileName: string): string {
    return `${position}. ${truncateFileName(fileName)}`;
}

export function formatBatchHeader(count: number): string {
    return `Batch (${count} documents)`;
}

export function isTabActionable(status: TabStatus): boolean {
    return status === 'Pending' || status === 'Signed';
}

export function isTabDone(status: TabStatus): boolean {
    return status === 'Approved' || status === 'Rejected' || status === 'Canceled';
}

export function formatBatchProgress(tabs: { status: TabStatus }[]): string {
    const done = tabs.filter(t => isTabDone(t.status)).length;
    return `${done} of ${tabs.length} completed`;
}

/** Maps a re-read (non-Pending) task status to a tab status. */
export function mapTaskStatusToTabStatus(taskStatus: string): TabStatus {
    if (taskStatus === 'Approved') return 'Approved';
    if (taskStatus === 'Rejected') return 'Rejected';
    return 'Canceled';
}

/** Derives the tab status using the precedence defined in the design. */
export function deriveTabStatus(input: ITabStatusInput): TabStatus {
    if (input.decision) return input.decision;
    if (input.processCanceled) return 'Canceled';
    if (input.reReadTaskStatus !== undefined && input.reReadTaskStatus !== PENDING_STATUS) {
        return mapTaskStatusToTabStatus(input.reReadTaskStatus);
    }
    if (input.loadError) return 'Error';
    if (!input.loaded || input.viewOnly) return 'Pending';
    const allSigned = input.placeholders.every(p => !!p.signatureData);
    return allSigned ? 'Signed' : 'Pending';
}

/**
 * Index of the next Pending/Signed tab after `fromIndex`, wrapping around and
 * excluding `fromIndex` itself. Returns undefined when there is none.
 */
export function selectNextActionableTab(tabs: { status: TabStatus }[], fromIndex: number): number | undefined {
    const n = tabs.length;
    if (n === 0) return undefined;
    for (let offset = 1; offset < n; offset++) {
        const j = (((fromIndex + offset) % n) + n) % n;
        if (j !== fromIndex && isTabActionable(tabs[j].status)) return j;
    }
    return undefined;
}

export function hasUnsavedWork(work: ITabWorkView): boolean {
    if (work.placeholders.some(p => !!p.signatureData)) return true;
    if (work.paths.length > 0 || work.texts.length > 0) return true;
    if (work.rotation !== work.initialRotation) return true;
    return false;
}

/**
 * Records a decision for one tab. Returns a new map in which only the `taskId` entry
 * gets `decision` and `loaded: true`; other entries are the same objects. An entry that
 * already has a decision keeps it (the input map is returned unchanged).
 */
export function applyDecision(
    meta: ReadonlyMap<number, ITabRuntime>,
    taskId: number,
    decision: 'Approved' | 'Rejected'
): Map<number, ITabRuntime> {
    const current = meta.get(taskId);
    if (current && current.decision) return meta as Map<number, ITabRuntime>;
    const next = new Map<number, ITabRuntime>(meta);
    const base: ITabRuntime = current || {
        loaded: true,
        initialRotation: 0,
        rotationKnown: false,
        processCanceled: false,
        loadError: false
    };
    next.set(taskId, { ...base, decision, loaded: true });
    return next;
}

/** 'step' while any tab is still Pending or Signed, otherwise 'summary'. */
export function decideCompletion(tabs: { status: TabStatus }[]): 'step' | 'summary' {
    return tabs.some(t => isTabActionable(t.status)) ? 'step' : 'summary';
}

/**
 * Races `promise` against a timer of `ms` milliseconds. The timer rejects with an
 * Error whose name is 'TimeoutError'. The timer is cleared when the promise settles first.
 * The underlying request is not aborted.
 */
export function withTimeout<T>(promise: Promise<T>, ms: number, label: string): Promise<T> {
    let timer: ReturnType<typeof setTimeout> | undefined;
    const timeout = new Promise<never>((_resolve, reject) => {
        timer = setTimeout(() => {
            const err = new Error(`${label} timed out after ${ms} ms`);
            err.name = 'TimeoutError';
            reject(err);
        }, ms);
    });
    const clear = (): void => {
        if (timer !== undefined) clearTimeout(timer);
    };
    const guarded = promise.then(
        value => { clear(); return value; },
        err => { clear(); throw err; }
    );
    return Promise.race([guarded, timeout]);
}

/**
 * Builds BatchTabStrip views. The active tab uses the live placeholders; other tabs use
 * their snapshot placeholders, and count as not loaded when they have no snapshot.
 */
export function buildTabViews(
    tabs: IBatchTab[],
    activeTaskId: number | undefined,
    activePlaceholders: { signatureData?: string }[],
    meta: Map<number, ITabRuntime>,
    snapshotPlaceholders: (taskId: number) => { signatureData?: string }[] | undefined
): IBatchTabView[] {
    return tabs.map(tab => {
        const isActive = tab.taskId === activeTaskId;
        const m = meta.get(tab.taskId);
        const saved = isActive ? activePlaceholders : snapshotPlaceholders(tab.taskId);
        const status = deriveTabStatus({
            decision: m ? m.decision : undefined,
            processCanceled: !!m && m.processCanceled,
            reReadTaskStatus: m ? m.reReadTaskStatus : undefined,
            loadError: !!m && m.loadError,
            loaded: !!m && m.loaded && saved !== undefined,
            placeholders: saved || [],
            viewOnly: !!m && m.viewOnly
        });
        return {
            taskId: tab.taskId,
            label: formatTabLabel(tab.position, tab.fileName),
            status,
            isActive,
            isDirty: false,
            title: tab.fileName
        };
    });
}

/** A tab is read-only when it is done (Approved, Rejected, Canceled), in Error, shows a notice, or is a FIN_CC view. */
export function isTabReadOnly(meta: ITabRuntime | undefined, placeholders: { signatureData?: string }[], hasNotice: boolean): boolean {
    if (hasNotice) return true;
    if (!meta) return false;
    if (meta.viewOnly) return true;
    const status = deriveTabStatus({
        decision: meta.decision,
        processCanceled: meta.processCanceled,
        reReadTaskStatus: meta.reReadTaskStatus,
        loadError: meta.loadError,
        loaded: meta.loaded,
        placeholders
    });
    return isTabDone(status) || status === 'Error';
}

/** "Batch complete: 2 approved, 1 rejected, 1 canceled." with ", 1 error" only when the error count is above 0. */
export function formatBatchSummary(summary: IBatchSummary): string {
    const parts = [`${summary.approved} approved`, `${summary.rejected} rejected`, `${summary.canceled} canceled`];
    if (summary.error > 0) parts.push(`${summary.error} error${summary.error === 1 ? '' : 's'}`);
    return `Batch complete: ${parts.join(', ')}.`;
}

/** "{fileName} has been {approved|rejected}. {n} document(s) remaining." */
export function formatBatchStepMessage(fileName: string, decision: 'Approved' | 'Rejected', remaining: number): string {
    const verb = decision === 'Approved' ? 'approved' : 'rejected';
    return `${fileName} has been ${verb}. ${remaining} document${remaining === 1 ? '' : 's'} remaining.`;
}

export function summarizeBatch(tabs: { status: TabStatus }[]): IBatchSummary {
    const summary: IBatchSummary = { approved: 0, rejected: 0, canceled: 0, error: 0 };
    tabs.forEach(t => {
        if (t.status === 'Approved') summary.approved++;
        else if (t.status === 'Rejected') summary.rejected++;
        else if (t.status === 'Canceled') summary.canceled++;
        else if (t.status === 'Error') summary.error++;
    });
    return summary;
}
