// Batch tab switching and per-tab loading for InitiateEsignForm.
// Keeps the form methods thin: the form passes in what is needed and applies the results.
import { FormCustomizerContext } from "@microsoft/sp-listview-extensibility";
import { SPFI } from "@pnp/sp";
import { IInitiateEsignFormState, IPathAnnotation } from "../../../common/models/IEsignState";
import { IBatchDiscoveryResult, IBatchTab, IBatchTabView, ITabNotice, ITabRuntime, ITaskStatusSnapshot } from "../../../common/models/IBatchTabs";
import { EsignDataService, IEsignDataResult, IProcessCancelInfo } from "../../../common/services/EsignDataService";
import { getSP } from "../../../common/pnpjsConfig";
import { generatePDFHash } from "../../../common/utils/HashHelper";
import { pickDocState, mergeDocState, withTimeout, buildTabViews, CanvasUtils, applyDecision, decideCompletion, selectNextActionableTab, summarizeBatch,
    formatBatchSummary, formatBatchStepMessage, fileNameFromRef, isTabActionable, isTabDone, hasUnsavedWork } from "../../../common/utils";

/**
 * Per-document state fields saved into a tab snapshot when the user leaves a tab
 * and restored when the user returns (batch mode only).
 */
export const DOC_STATE_KEYS = [
    // Document
    'fileUrl', 'numPages', 'serverRelativeUrl', 'loading', 'error',
    // Process and signer
    'processId', 'processTitle', 'signingUserId', 'signingUserDisplayName', 'isDownloadable', 'isSecretaryOnly', 'isCcViewer',
    // Tab_Work
    'placeholders', 'paths', 'texts', 'rotation', 'approveComment', 'approveRemarks', 'rejectComment',
    // Remarks area and label of the document's approval box
    'remarksArea', 'remarksLabel',
    // Tab result (the tab decision lives in ITabRuntime)
    'tabNotice', 'isFileNotFoundDialogOpen'
] as const;

export type DocStateKey = typeof DOC_STATE_KEYS[number];

/** Saved document state of one tab. */
export type ITabDocState = Pick<IInitiateEsignFormState, DocStateKey>;

/** Document state applied to a tab on its first visit, before its load starts. */
export const EMPTY_DOC_STATE: ITabDocState = {
    fileUrl: undefined,
    numPages: undefined,
    serverRelativeUrl: undefined,
    loading: true,
    error: undefined,
    processId: undefined,
    processTitle: undefined,
    signingUserId: undefined,
    signingUserDisplayName: undefined,
    isDownloadable: undefined,
    isSecretaryOnly: undefined,
    isCcViewer: undefined,
    placeholders: [],
    paths: [],
    texts: [],
    rotation: 0,
    approveComment: '',
    approveRemarks: '',
    remarksArea: undefined,
    remarksLabel: undefined,
    rejectComment: '',
    tabNotice: undefined,
    isFileNotFoundDialogOpen: false
};

/** Runtime values of a tab that has not been loaded yet. */
export const NEW_TAB_RUNTIME: ITabRuntime = { loaded: false, initialRotation: 0, rotationKnown: false, processCanceled: false, loadError: false };

/**
 * Existing document hash verification: fetches the blob behind fileUrl and compares its hash
 * with the stored HashHex. Returns true only on a confirmed mismatch; verification errors are
 * logged and treated as "no mismatch", as before.
 */
export async function isDocumentHashMismatch(fileUrl: string, expectedHash: string | undefined): Promise<boolean> {
    if (!expectedHash) return false;
    try {
        const blob = await fetch(fileUrl).then(r => r.blob());
        const currentHash = await generatePDFHash(blob);
        if (currentHash !== expectedHash) {
            console.warn("Hash Mismatch!", { expected: expectedHash, actual: currentHash });
            return true;
        }
    } catch (hashErr) {
        console.error("Hash verification failed", hashErr);
    }
    return false;
}

/**
 * Saves the current tab's document state into `snapshots` and returns the document state to show
 * for `targetTaskId`: its saved snapshot, or EMPTY_DOC_STATE when it was never visited
 * (`needsLoad` is then true).
 */
export function prepareTabSwitch(
    state: IInitiateEsignFormState,
    snapshots: Map<number, ITabDocState>,
    targetTaskId: number
): { docState: ITabDocState; needsLoad: boolean } {
    if (state.activeTaskId !== undefined) {
        snapshots.set(state.activeTaskId, pickDocState(state, DOC_STATE_KEYS) as ITabDocState);
    }
    const saved = snapshots.get(targetTaskId);
    if (!saved) {
        // Placeholder snapshot while the load runs, so returning to this tab does not start a second load.
        snapshots.set(targetTaskId, EMPTY_DOC_STATE);
    }
    return { docState: saved || EMPTY_DOC_STATE, needsLoad: !saved };
}

/** State after showing a tab: the tab's document state replaces the current one; mode and editing state reset. */
export function applyTabDocState(prev: IInitiateEsignFormState, docState: ITabDocState, taskId: number): IInitiateEsignFormState {
    return {
        ...mergeDocState(prev, docState), annotationMode: 'view', activeTaskId: taskId, editingTextId: undefined, draggingTextId: undefined,
        isTabStatusChecking: false // a re-read of the previous tab no longer applies; the new tab starts its own
    };
}

/**
 * Tab strip views with derived statuses; a tab whose document is loading shows a spinner (Req 10.10).
 * `isDirty`: unsaved Tab_Work (hasUnsavedWork, no comment checks) of the active state or the tab snapshot,
 * compared with the tab's initial rotation; Approved, Rejected, and Canceled tabs are never dirty (Req 9.5, 9.6).
 */
export function buildTabStripViews(state: IInitiateEsignFormState, meta: Map<number, ITabRuntime>, snapshots: Map<number, ITabDocState>): IBatchTabView[] {
    const views = buildTabViews(state.batchTabs || [], state.activeTaskId, state.placeholders, meta, (id) => snapshots.get(id)?.placeholders);
    return views.map(v => {
        const work: ITabDocState | undefined = v.isActive ? state : snapshots.get(v.taskId);
        const isDirty = !!work && !isTabDone(v.status) && hasUnsavedWork({
            placeholders: work.placeholders || [], paths: work.paths || [], texts: work.texts || [],
            rotation: work.rotation, initialRotation: meta.get(v.taskId)?.initialRotation ?? 0
        });
        return { ...v, isDirty, isLoading: v.isActive ? !!state.loading : !!work?.loading };
    });
}

/** True when any tab that is not Approved, Rejected, or Canceled has unsaved Tab_Work (beforeunload, Req 9.4, 9.7). */
export function hasUnsavedBatchWork(state: IInitiateEsignFormState, meta: Map<number, ITabRuntime>, snapshots: Map<number, ITabDocState>): boolean {
    return buildTabStripViews(state, meta, snapshots).some(v => v.isDirty);
}

/** Outcome of loading one batch tab. */
export interface ITabLoadResult {
    docState: ITabDocState;
    loadError: boolean;
    hashMismatch: boolean;
    error?: unknown;
    /** Set when the task was already Approved or Rejected: the tab is loaded view-only. */
    completedStatus?: string;
    /** Loaded for a FIN_CC viewer: view-only, never cancels anything. */
    ccViewer?: boolean;
}

/** Integrity notice of a view-only tab; nothing is canceled. */
const COMPLETED_INTEGRITY_NOTICE: ITabNotice = {
    type: 'error',
    title: "Document Integrity Error",
    message: "The document no longer matches the approval record. It may have been modified after the decision."
};

/** Info notice of a document opened by a FIN_CC viewer. */
const CC_VIEW_NOTICE: ITabNotice = {
    type: 'actioned',
    title: "View Only (Finance CC)",
    message: "You are viewing this document as Finance CC. No action is required from you."
};

/** Integrity notice of a document opened by a FIN_CC viewer; nothing is canceled. */
const CC_INTEGRITY_NOTICE: ITabNotice = {
    type: 'error',
    title: "Document Integrity Error",
    message: "The document no longer matches the approval record. It is shown for viewing only."
};

/**
 * Document state of a loaded task. A completed (Approved or Rejected) task is view-only: its signatures are
 * already burned into the PDF, so no placeholders are shown, and it gets the "Already ..." notice
 * (or the integrity notice on a hash mismatch, without canceling anything).
 */
export function toTabDocState(result: IEsignDataResult, hashMismatch: boolean): ITabDocState {
    const completed = EsignDataService.isCompletedTaskStatus(result.taskStatus);
    const docState: ITabDocState = {
        ...EMPTY_DOC_STATE,
        fileUrl: result.fileUrl,
        loading: false,
        placeholders: completed || result.isCcViewer ? [] : result.placeholders,
        serverRelativeUrl: result.serverRelativeUrl,
        processId: result.processId,
        processTitle: result.processTitle,
        signingUserId: result.firstAssignedUserId,
        signingUserDisplayName: result.signerName,
        isDownloadable: result.isDownloadable,
        isSecretaryOnly: result.isSecretaryOnly,
        isCcViewer: result.isCcViewer,
        remarksArea: result.remarksArea,
        remarksLabel: result.remarksLabel
    };
    // FIN_CC: no signing boxes; a hash mismatch only shows the integrity notice (a viewer never cancels)
    if (result.isCcViewer) return { ...docState, tabNotice: hashMismatch ? CC_INTEGRITY_NOTICE : CC_VIEW_NOTICE };
    if (!completed) return { ...docState, error: hashMismatch ? "The document source has been modified externally." : undefined };
    return { ...docState, tabNotice: hashMismatch ? COMPLETED_INTEGRITY_NOTICE : completedTaskNotice(result.taskStatus as string) };
}

/** Info notice of a view-only tab whose task is already Approved or Rejected. */
export function completedTaskNotice(taskStatus: string): ITabNotice {
    const verb = taskStatus.toLowerCase();
    return { type: 'actioned', title: `Already ${taskStatus}`, message: `This document has already been ${verb}. It is shown for viewing only.` };
}

/**
 * loadTabDocument limited to `ms` milliseconds (Requirement 10.11). On timeout the result is a load
 * error with "The document failed to load."; the request is not aborted, so the blob URL of a late
 * result is released. Never throws.
 */
export async function loadTabDocumentWithTimeout(context: FormCustomizerContext, taskId: number, ms: number): Promise<ITabLoadResult> {
    const load = loadTabDocument(context, taskId);
    try {
        return await withTimeout(load, ms, 'tab load');
    } catch (err) {
        console.error(`Batch tab load for task ${taskId} did not finish in time`, err);
        load.then(late => { if (late.docState.fileUrl) URL.revokeObjectURL(late.docState.fileUrl); }).catch(() => undefined);
        return { docState: { ...EMPTY_DOC_STATE, loading: false, error: "The document failed to load." }, loadError: true, hashMismatch: false, error: err };
    }
}

/** Resizes the pen overlay canvas of one page to its rendered size and redraws the given paths on it. */
export function redrawPageOverlay(container: HTMLElement | undefined, pageNum: number, paths: IPathAnnotation[]): void {
    const canvas = container ? container.querySelector(`canvas[data-page="${pageNum}"]`) as HTMLCanvasElement : undefined;
    if (!canvas) return;
    const rect = canvas.getBoundingClientRect();
    if (rect.width > 0 && rect.height > 0 && (canvas.width !== rect.width || canvas.height !== rect.height)) {
        canvas.width = rect.width;
        canvas.height = rect.height;
    }
    CanvasUtils.drawPathsOnCanvas(canvas, paths, pageNum);
}

/**
 * Loads one batch tab: document, metadata and the existing hash verification.
 * An Approved or Rejected task loads view-only (see toTabDocState).
 * Never throws and never opens dialogs; errors are returned in the result.
 */
export async function loadTabDocument(context: FormCustomizerContext, taskId: number): Promise<ITabLoadResult> {
    try {
        const result = await EsignDataService.getFileAndMetadataForTask(context, taskId, { allowCompleted: true });
        const hashMismatch = await isDocumentHashMismatch(result.fileUrl, result.hashHex);
        const docState = toTabDocState(result, hashMismatch);
        if (result.isCcViewer) {
            const completedStatus = result.taskStatus && result.taskStatus !== 'Pending' ? result.taskStatus : undefined;
            return { docState, loadError: false, hashMismatch: false, completedStatus, ccViewer: true };
        }
        if (EsignDataService.isCompletedTaskStatus(result.taskStatus)) {
            return { docState, loadError: false, hashMismatch: false, completedStatus: result.taskStatus };
        }
        return { docState, loadError: hashMismatch, hashMismatch };
    } catch (err) {
        console.error(`Error loading batch tab for task ${taskId}:`, err);
        const e = err as { title?: string; message?: string };
        const message = e && e.title ? `${e.title}: ${e.message || ''}` : (e && e.message) || "Failed to load document.";
        return { docState: { ...EMPTY_DOC_STATE, loading: false, error: message }, loadError: true, hashMismatch: false, error: err };
    }
}

/**
 * Batch discovery for the entry task, limited to 15 s (D14, Req 1.10, 1.11). Returns the result only when
 * there is more than one tab and the entry task is one of them (D9). Errors and timeouts are logged and
 * return undefined, so the form stays in single-document mode. Never throws.
 */
export async function discoverBatchTabs(
    context: FormCustomizerContext,
    entryProcessId: number,
    entryTaskId: number,
    isStale: () => boolean,
    asCcViewer: boolean = false
): Promise<IBatchDiscoveryResult | undefined> {
    try {
        // Same SPFI as the entry load / getProcessCancelInfo; Tasks list = form context list.
        const found = await withTimeout(
            EsignDataService.discoverBatch(getSP(context), context.list.guid.toString(), entryProcessId, entryTaskId, isStale, asCcViewer),
            15_000,
            'batch discovery'
        );
        if (!found || found.tabs.length <= 1 || !found.tabs.some(t => t.taskId === entryTaskId)) return undefined;
        return found;
    } catch (err) {
        if (err instanceof Error && err.name === 'TimeoutError') {
            console.error("Batch discovery timed out; continuing in single-document mode.", err);
        } else {
            console.error("Batch discovery failed; continuing in single-document mode.", err);
        }
        return undefined;
    }
}

// ---------------------------------------------------------------------------
// Per-tab outcomes: status re-read, load errors, cancel re-check (Req 4.6, 4.7, 7.2-7.9, 10.1-10.6)
// ---------------------------------------------------------------------------

/** Title of the notice shown when a status check fails (Req 7.6). The next activation (or Retry) re-reads and clears it. */
export const STATUS_UNVERIFIED_TITLE = "Status Not Verified";
const STATUS_UNVERIFIED_NOTICE: ITabNotice = { type: 'error', title: STATUS_UNVERIFIED_TITLE, message: "The document status could not be verified." };
const INTEGRITY_TITLE = "Document Integrity Error";
const NOT_FOUND_TITLE = "Document Cannot Be Opened";
/** SharePoint answers "does not exist" both for a missing file and for one the approver cannot access,
 *  so the tab only explains; the request is never canceled from the approver's side. */
const NOT_FOUND_MESSAGE = "This document could not be opened for you. You may not have access to the file (or to the eSign lists), " +
    "or it was moved, renamed or deleted. The request was not canceled: ask the requestor or an eSign admin to check the file " +
    "and your access, then open the task again.";

/**
 * Result of a status re-read, tab load, or cancel re-check. The form merges `meta` into `_tabMeta`
 * and applies `outcomeStatePatch` to the tab state.
 */
export interface ITabOutcome {
    meta: Partial<ITabRuntime>;
    /** Notice to show; undefined keeps the current notice, except an unverified notice, which is cleared. */
    tabNotice?: ITabNotice;
    /** Discard Tab_Work without saving (Req 7.4, 7.5, 7.7). */
    discardWork: boolean;
}

/** Cancels a process (and the tab's task) without redirecting; resolves true when the cancel writes succeeded. */
export type TabCancelFn = (processId: number, details: string) => Promise<boolean>;

const UNVERIFIED_OUTCOME: ITabOutcome = { meta: {}, tabNotice: STATUS_UNVERIFIED_NOTICE, discardWork: false };

/** "Request Canceled" notice with the existing getCanceledDialogContent details. */
function canceledNotice(info: IProcessCancelInfo | undefined, action?: 'approval' | 'rejection'): ITabNotice {
    if (!info) return { type: 'canceled', title: "Request Canceled", message: "This request has been canceled." };
    const dialog = EsignDataService.getCanceledDialogContent(info, action);
    return { type: 'canceled', title: dialog.title, message: dialog.message, details: dialog.details };
}

/**
 * Maps a re-read task/process status to an outcome:
 * process Canceled → Canceled with details (7.5); task not Pending or not assigned → validateTaskAccess
 * message, status from mapTaskStatusToTabStatus (7.4); process neither Processing nor Canceled → Canceled (7.7);
 * otherwise no change (controls may be enabled).
 */
export async function evaluateStatusSnapshot(sp: SPFI, snap: ITaskStatusSnapshot): Promise<ITabOutcome> {
    if (snap.processStatus === 'Canceled' && (!snap.accessError || snap.taskStatus === 'Canceled')) {
        const info = await EsignDataService.getProcessCancelInfo(sp, snap.processId);
        return { meta: { processCanceled: true }, tabNotice: canceledNotice(info), discardWork: true };
    }
    if (snap.accessError) {
        // A still-Pending task that is no longer assigned is recorded as a non-Pending value, so it maps to Canceled.
        const reReadTaskStatus = snap.taskStatus === 'Pending' ? 'NotAssigned' : snap.taskStatus;
        return { meta: { reReadTaskStatus }, tabNotice: { type: 'actioned', ...snap.accessError }, discardWork: true };
    }
    if (snap.processStatus !== 'Processing') {
        const tabNotice: ITabNotice = { type: 'canceled', title: "No Longer Awaiting Approval", message: "This document is no longer awaiting approval." };
        return { meta: { processCanceled: true }, tabNotice, discardWork: true };
    }
    return { meta: {}, discardWork: false };
}

/**
 * Status re-read of a restored tab, limited to 10 s (Req 7.2-7.7). A failure or timeout returns the
 * "could not be verified" notice and leaves status and Tab_Work unchanged (7.6). Never throws.
 */
export async function recheckTabStatus(sp: SPFI, tasksListId: string, taskId: number): Promise<ITabOutcome> {
    try {
        const snap = await withTimeout(EsignDataService.getTaskStatusSnapshot(sp, tasksListId, taskId), 10_000, 'status re-read');
        return await evaluateStatusSnapshot(sp, snap);
    } catch (err) {
        console.error(`Status re-read for batch task ${taskId} failed`, err);
        return UNVERIFIED_OUTCOME;
    }
}

/**
 * Cancel re-check before a batch decision (Req 7.8, 7.9). Undefined when the process is not canceled.
 * A canceled process gives Canceled with the interrupted-action message; a failed re-check gives the
 * "could not be verified" notice. In both cases nothing must be written. Never throws.
 */
export async function recheckBeforeDecision(sp: SPFI, processId: number, action: 'approval' | 'rejection'): Promise<ITabOutcome | undefined> {
    try {
        const info = await EsignDataService.getProcessCancelInfo(sp, processId);
        return info ? { meta: { processCanceled: true }, tabNotice: canceledNotice(info, action), discardWork: false } : undefined;
    } catch (err) {
        console.error("Cancel re-check before the decision failed; nothing was written.", err);
        return UNVERIFIED_OUTCOME;
    }
}

/** State after an outcome on the active tab: the notice, discarded Tab_Work when required, and the re-read ended. */
export function applyOutcomeToState(state: IInitiateEsignFormState, outcome: ITabOutcome, initialRotation: number): IInitiateEsignFormState {
    return { ...state, ...outcomeStatePatch(state, outcome, initialRotation), isTabStatusChecking: false };
}

/** State changes for an outcome on the active tab: the notice and, when required, discarded Tab_Work. */
export function outcomeStatePatch(state: ITabDocState, outcome: ITabOutcome, initialRotation: number): Partial<ITabDocState> {
    const patch: Partial<ITabDocState> = {};
    if (outcome.tabNotice) patch.tabNotice = outcome.tabNotice;
    else if (state.tabNotice && state.tabNotice.title === STATUS_UNVERIFIED_TITLE) patch.tabNotice = undefined;
    if (outcome.discardWork) {
        patch.placeholders = (state.placeholders || []).map(p => ({ ...p, signatureData: undefined }));
        patch.paths = [];
        patch.texts = [];
        patch.rotation = initialRotation;
        patch.approveComment = '';
        patch.approveRemarks = '';
        patch.rejectComment = '';
    }
    return patch;
}

/**
 * True when a restored tab needs the status re-read: it is not already Approved, Rejected, or Canceled (Req 7.2).
 * A FIN_CC view is never re-read: the re-read validates the task assignment, which a viewer does not have.
 */
export function needsStatusRecheck(meta: ITabRuntime | undefined): boolean {
    if (!meta) return true;
    const reReadDone = meta.reReadTaskStatus !== undefined && meta.reReadTaskStatus !== 'Pending';
    return !meta.decision && !meta.processCanceled && !reReadDone && !meta.viewOnly;
}

/**
 * Turns a tab load result into the tab snapshot (with its notice) and the `_tabMeta` changes:
 * - hash mismatch: cancels the process via `cancel`; Canceled with "Document Integrity Error" (10.2),
 *   or Error with "could not be canceled" when the cancel write fails (10.3)
 * - file not found or not accessible: Error with an explanation; never cancels the request
 * - "Request Canceled": Canceled with the cancel details (4.6, 7.5)
 * - access error (validateTaskAccess): re-reads the status to map it (7.4); falls back to Error
 * - timeout or other errors: Error with the message (4.7, 10.11)
 * Never opens dialogs or redirects.
 */
export async function resolveTabLoad(
    sp: SPFI,
    tasksListId: string,
    taskId: number,
    result: ITabLoadResult,
    cancel: TabCancelFn
): Promise<{ docState: ITabDocState; meta: Partial<ITabRuntime> }> {
    const docState = result.docState;
    if (result.ccViewer) return { docState, meta: { loaded: true, loadError: false, viewOnly: true, reReadTaskStatus: result.completedStatus } };
    if (result.completedStatus) return { docState, meta: { loaded: true, loadError: false, reReadTaskStatus: result.completedStatus } };
    if (result.hashMismatch && docState.processId) {
        const canceled = await cancel(docState.processId, "Document Hash Mismatch");
        const tabNotice: ITabNotice = canceled
            ? { type: 'canceled', title: INTEGRITY_TITLE, message: "The document source has been modified externally. The process has been automatically canceled." }
            : { type: 'error', title: INTEGRITY_TITLE, message: "The document failed integrity verification and could not be canceled." };
        return { docState: { ...docState, error: undefined, tabNotice }, meta: { loaded: true, loadError: !canceled, processCanceled: canceled } };
    }
    if (!result.loadError) return { docState, meta: { loaded: true, loadError: false } };

    const err = result.error as { name?: string; title?: string; message?: string; details?: { label: string; value: string }[] } | undefined;
    const failed = (tabNotice: ITabNotice, meta: Partial<ITabRuntime> = {}): { docState: ITabDocState; meta: Partial<ITabRuntime> } =>
        ({ docState: { ...docState, tabNotice }, meta: { loaded: false, loadError: true, ...meta } });

    if (err && err.name === 'TimeoutError') return failed({ type: 'error', title: "Load Failed", message: "The document failed to load." });
    if (err && !err.title && err.message && err.message.indexOf("does not exist") !== -1) {
        return { docState: { ...docState, error: NOT_FOUND_MESSAGE, tabNotice: { type: 'notFound', title: NOT_FOUND_TITLE, message: NOT_FOUND_MESSAGE } }, meta: { loaded: false, loadError: true } };
    }
    if (err && err.title === "Request Canceled") {
        return failed({ type: 'canceled', title: err.title, message: err.message || '', details: err.details }, { processCanceled: true });
    }
    if (err && err.title) {
        const reRead = await recheckTabStatus(sp, tasksListId, taskId);
        if (reRead.tabNotice && reRead.tabNotice.title !== STATUS_UNVERIFIED_TITLE) return failed(reRead.tabNotice, reRead.meta);
        return failed({ type: 'error', title: err.title, message: err.message || '' });
    }
    return failed({ type: 'error', title: "Load Failed", message: docState.error || "Failed to load document." });
}

/**
 * First load of a batch tab limited to `ms` (Req 10.1, 10.9-10.11), resolved into the tab snapshot and `_tabMeta`
 * changes by resolveTabLoad. Returns undefined (and releases the blob URL) when `isStale()` turns true while it runs.
 * `cancel` receives the loaded document's process title. Never throws and never opens dialogs.
 */
export async function loadAndResolveTab(
    context: FormCustomizerContext,
    taskId: number,
    ms: number,
    isStale: () => boolean,
    cancel: (processId: number, details: string, processTitle: string | undefined) => Promise<boolean>
): Promise<{ docState: ITabDocState; meta: Partial<ITabRuntime> } | undefined> {
    const loaded = await loadTabDocumentWithTimeout(context, taskId, ms);
    if (isStale()) { if (loaded.docState.fileUrl) URL.revokeObjectURL(loaded.docState.fileUrl); return undefined; }
    const resolved = await resolveTabLoad(getSP(context), context.list.guid.toString(), taskId, loaded,
        (processId, details) => cancel(processId, details, loaded.docState.processTitle));
    if (isStale()) { if (resolved.docState.fileUrl) URL.revokeObjectURL(resolved.docState.fileUrl); return undefined; }
    return resolved;
}

/**
 * When batch mode turns on: records the entry tab as loaded (with its initial rotation, when read) and saves its snapshot.
 * `completedStatus` marks a view-only entry task (Approved or Rejected).
 */
export function registerEntryTab(
    state: IInitiateEsignFormState,
    meta: Map<number, ITabRuntime>,
    snapshots: Map<number, ITabDocState>,
    entryTaskId: number,
    initialRotation: number | undefined,
    completedStatus?: string,
    viewOnly?: boolean
): void {
    meta.set(entryTaskId, {
        loaded: true, initialRotation: initialRotation ?? 0, rotationKnown: initialRotation !== undefined, processCanceled: false, loadError: false,
        reReadTaskStatus: completedStatus, viewOnly
    });
    snapshots.set(entryTaskId, pickDocState(state, DOC_STATE_KEYS) as ITabDocState);
}

/**
 * When batch mode turns on: tabs whose task was already Approved, Rejected, or Canceled at discovery get that status
 * before they are loaded, so the strip shows it, they count as completed, and no status re-read runs for them.
 */
export function seedCompletedTabs(meta: Map<number, ITabRuntime>, tabs: IBatchTab[], entryTaskId: number): void {
    tabs.forEach(tab => {
        if (tab.taskId === entryTaskId || tab.taskStatus === 'Pending' || meta.has(tab.taskId)) return;
        meta.set(tab.taskId, { ...NEW_TAB_RUNTIME, reReadTaskStatus: tab.taskStatus });
    });
}

/**
 * Remembers page-1 rotation the first time it is read: as the active tab's initial rotation in `meta`, or,
 * before batch mode (no active tab), as the entry document's rotation. Returns the entry rotation to keep.
 */
export function recordInitialRotation(meta: Map<number, ITabRuntime>, activeTaskId: number | undefined, entryRotation: number | undefined, rotation: number): number | undefined {
    if (activeTaskId === undefined) return entryRotation === undefined ? rotation : entryRotation;
    const current = meta.get(activeTaskId);
    if (current && !current.rotationKnown) meta.set(activeTaskId, { ...current, initialRotation: rotation, rotationKnown: true });
    return entryRotation;
}

// ---------------------------------------------------------------------------
// Batch decisions: step dialog, batch summary, failed save (Req 5.1-5.3, 5.7, 5.8, 6.4, 6.5, 11.6)
// ---------------------------------------------------------------------------

/** File name of the active tab: the loaded document's name, else the tab's process file name. */
function activeFileName(state: IInitiateEsignFormState): string {
    if (state.serverRelativeUrl) return fileNameFromRef(state.serverRelativeUrl);
    const tab = (state.batchTabs || []).find(t => t.taskId === state.activeTaskId);
    return tab ? tab.fileName : fileNameFromRef(undefined);
}

/** Result of a saved batch decision: the new `_tabMeta` and the state patch that opens the step dialog or the summary. */
export interface IBatchDecisionResult {
    meta: Map<number, ITabRuntime>;
    statePatch: Partial<IInitiateEsignFormState>;
}

/**
 * Records `decision` for the active tab only (applyDecision; other tabs keep their status and Tab_Work) and
 * reads no SharePoint data. Closes the approve/reject dialogs and clears the active tab's notice. With a tab
 * still Pending or Signed it opens the step dialog (Req 5.1, 5.11), otherwise the success dialog with the
 * batch summary (Req 5.3).
 */
export function completeBatchDecision(
    state: IInitiateEsignFormState,
    meta: Map<number, ITabRuntime>,
    snapshots: Map<number, ITabDocState>,
    decision: 'Approved' | 'Rejected'
): IBatchDecisionResult {
    const nextMeta = state.activeTaskId !== undefined ? applyDecision(meta, state.activeTaskId, decision) : meta;
    const views = buildTabStripViews(state, nextMeta, snapshots);
    const closed: Partial<IInitiateEsignFormState> = { isSaving: false, isApproveDialogOpen: false, isRejectDialogOpen: false, tabNotice: undefined };
    if (decideCompletion(views) === 'step') {
        const remaining = views.filter(v => isTabActionable(v.status)).length;
        return { meta: nextMeta, statePatch: { ...closed, isBatchStepDialogOpen: true, batchStepMessage: formatBatchStepMessage(activeFileName(state), decision, remaining) } };
    }
    return { meta: nextMeta, statePatch: { ...closed, isSuccessDialogOpen: true, successMessage: formatBatchSummary(summarizeBatch(views)) } };
}

/** Task of the first Pending or Signed tab after the active tab, wrapping around (Req 5.2); undefined when none. */
export function nextActionableTabId(state: IInitiateEsignFormState, meta: Map<number, ITabRuntime>, snapshots: Map<number, ITabDocState>): number | undefined {
    const views = buildTabStripViews(state, meta, snapshots);
    const index = selectNextActionableTab(views, views.findIndex(v => v.isActive));
    return index !== undefined ? views[index].taskId : undefined;
}

/**
 * State after a failed approve or reject write. Single-document mode: today's error. Batch mode: the dialog closes
 * without clearing the comment, the tab keeps its status and Tab_Work, and "{fileName}: the decision was not saved."
 * is shown until dismissed (Req 5.7, 5.8).
 */
export function decisionFailedPatch(state: IInitiateEsignFormState, isBatch: boolean, singleMessage: string): Partial<IInitiateEsignFormState> {
    if (!isBatch) return { isSaving: false, error: singleMessage };
    return { isSaving: false, isApproveDialogOpen: false, isRejectDialogOpen: false, isBatchDecisionError: true, error: `${activeFileName(state)}: the decision was not saved.` };
}
