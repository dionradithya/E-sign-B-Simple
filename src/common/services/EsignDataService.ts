import { SPFI, SPFx } from "@pnp/sp";
import { Web } from "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/files";
import { FormCustomizerContext } from "@microsoft/sp-listview-extensibility";
import { IRemarksArea, IRemarksState, ISignaturePlaceholder } from "../models/IEsignState";
import { LIST_TASKS, LIST_PROCESS, LIST_APPROVAL_MAP, FIN_CC_ROLE, SYSTEM_CANCEL_PREFIX, FLOW_NOT_FOUND_NOTE } from "../constants";
import { getSP } from "../pnpjsConfig";
import { generatePDFHash } from "../utils/HashHelper";
import { ICancelExplanation, explainCancel } from "../utils/CancelReasons";
import { decisionTime } from "../utils/DecisionTime";
import { uniqBy } from "@microsoft/sp-lodash-subset";
import { getSiteUrlFromPath, escapeODataString, chunk, buildBatchTabs, isFinancePath } from "../utils";
import { IBatchDiscoveryResult, IBatchInfo, IBatchProcess, IBatchTaskRow, ITaskStatusSnapshot } from "../models/IBatchTabs";

/** Number of process IDs per OData "or" filter, to stay under URL length limits. */
const BATCH_FILTER_CHUNK_SIZE = 20;
/** Page size for batch queries, so results are not truncated by default paging. */
const BATCH_QUERY_TOP = 5000;
/** Most recent decisions loaded for My Approval History. */
export const APPROVAL_HISTORY_TOP = 1000;

interface IPersonRef { Id: number; }

/** Returns true when the person field value (single or multi) contains the user ID. */
function personFieldContains(value: IPersonRef | IPersonRef[] | undefined, userId: number): boolean {
    if (Array.isArray(value)) {
        return value.some(u => !!u && u.Id === userId);
    }
    return !!value && value.Id === userId;
}

/**
 * Result interface for file and metadata fetching
 */
export interface IEsignDataResult {
    fileUrl: string;
    placeholders: ISignaturePlaceholder[];
    serverRelativeUrl: string;
    processId: number;
    processTitle: string;
    hashHex?: string;
    firstAssignedUserId?: number;
    signerName?: string;
    isDownloadable?: boolean;
    isSecretaryOnly?: boolean;
    taskStatus?: string;
    /** The user is not on the task but holds the FIN_CC role: the Finance batch document is loaded view-only. */
    isCcViewer?: boolean;
    /** Approval-box remarks area from ProcessData; undefined when the request has none */
    remarksArea?: IRemarksArea;
    /** Approval-box cell of the assignee (e.g. "Treasury"), printed in front of their remark */
    remarksLabel?: string;
}

/** Approval progress of one process, derived from its tasks (Pending Tasks overview). */
export interface IProcessProgress {
    /** StepApprover of the current Pending task (lowest when several are Pending) */
    step?: number;
    /** Highest TotalApprover among the process tasks */
    totalSteps?: number;
    approvedCount: number;
    /** First assignee of each Pending task */
    waitingFor: string[];
    /** Task to open: the earliest Pending task, else the latest task */
    openTaskId?: number;
}

/** One decision of a user as approver (Pending Tasks: My Approval History). */
export interface IApprovalHistoryItem {
    taskId: number;
    processId: number;
    processTitle: string;
    fileRef: string;
    /** Approved or Rejected */
    decision: string;
    decidedOn: string;
    comments: string;
    step?: number;
    totalSteps?: number;
    /** Set when the user decided as a delegate: the approver they decided for */
    onBehalfOf?: string;
    /** Set when a delegate decided for the user */
    decidedBy?: string;
    /** The user took this decision personally (not a delegate acting for them) */
    decidedByMe?: boolean;
    requestorName?: string;
    /** Current status of the request (Processing, Approved, Rejected, Canceled, ...) */
    documentStatus?: string;
    isDownloadable?: boolean;
}

/** One document (Process item) of a Finance batch in the FIN_CC overview. */
export interface ICcBatchDocument {
    Id: number;
    Title: string;
    Status: string;
    Created: string;
    FileRef0?: string;
    Requestor?: { Id: number; Title: string };
}

/** A Finance batch with at least one Processing document, for the FIN_CC overview. */
export interface ICcBatch {
    batchId: string;
    documents: ICcBatchDocument[];
    requestorName: string;
    /** Created of the first document */
    created: string;
}

/**
 * Options for loading a task's file and metadata
 */
export interface IEsignLoadOptions {
    /** Loads an Approved or Rejected task assigned to the user for viewing, instead of throwing "Action Already Taken". */
    allowCompleted?: boolean;
}

/**
 * Access validation result
 */
export interface IAccessValidationResult {
    isValid: boolean;
    error?: {
        title: string;
        message: string;
    };
}

/**
 * Info about a canceled process, used to explain the cancellation to the approver
 */
export interface IProcessCancelInfo {
    documentName: string;
    canceledBy: string;
    canceledOn: string;
    isSystemCancel: boolean;
    reason?: string;
    /** For a system cancel: what happened and what to do (see explainCancel) */
    explanation?: ICancelExplanation;
}

/**
 * Label/value row shown under the blocking dialog message
 */
export interface IDialogDetail {
    label: string;
    value: string;
}

/**
 * Blocking dialog content for a canceled request
 */
export interface ICanceledDialogContent {
    title: string;
    message: string;
    details: IDialogDetail[];
}


/**
 * Service for handling eSign document data operations
 */
export class EsignDataService {

    /**
     * Main method to fetch file and metadata for eSign process
     * 
     * @param context - Form Customizer context
     * @param options - Load options (see IEsignLoadOptions)
     * @returns Promise resolving to file URL, placeholders, and metadata
     * @throws Error if item ID is missing, file not found, or access denied
     */
    public static getFileAndMetadata(
        context: FormCustomizerContext,
        options: IEsignLoadOptions = {}
    ): Promise<IEsignDataResult> {
        // context.itemId may be undefined; the missing-ID check below still throws the same error.
        return this.getFileAndMetadataForTask(context, context.itemId as number, options);
    }

    /**
     * Fetches file and metadata for a specific task item in the current list
     *
     * @param context - Form Customizer context
     * @param taskId - ID of the task item in the current list
     * @param options - Load options (see IEsignLoadOptions)
     * @returns Promise resolving to file URL, placeholders, and metadata
     * @throws Error if item ID is missing, file not found, or access denied
     */
    public static async getFileAndMetadataForTask(
        context: FormCustomizerContext,
        taskId: number,
        options: IEsignLoadOptions = {}
    ): Promise<IEsignDataResult> {
        const sp: SPFI = getSP(context);
        const listId = context.list.guid.toString();
        const itemId = taskId;

        if (!itemId) {
            throw new Error("Item ID is missing.");
        }

        // 1. Get Field Definition to know Target List ID for ProcessID lookup
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const fieldDef: any = await sp.web.lists
            .getById(listId)
            .fields.getByInternalNameOrTitle("ProcessID")
            .select("LookupList")();

        const targetListId = fieldDef.LookupList;

        // 2. Get Task Item -> Expand ProcessID (ID and Title) and AssignedTo
        const item = await sp.web.lists
            .getById(listId)
            .items.getById(itemId)
            .select(
                "ProcessID/Id",
                "ProcessID/Title",
                "Status",
                "AssignedTo/Id",
                "AssignedTo/Title",
                "AssignedTo/EMail",
                "Secretary/Id",    
                "Secretary/Title",
                "Secretary/EMail"
            )
            .expand("ProcessID", "AssignedTo", "Secretary")();

        // 3. Validate Access
        const currentUser = await sp.web.currentUser();
        const validationResult = this.validateTaskAccess(item, currentUser);
        const isTaskCanceled = item.Status === 'Canceled';
        // View-only: an Approved or Rejected task the user is on loads without the status error
        const isOnTask = personFieldContains(item.AssignedTo, currentUser.Id) || personFieldContains(item.Secretary, currentUser.Id);
        const isViewOnly = !!options.allowCompleted && this.isCompletedTaskStatus(item.Status) && isOnTask;
        // FIN_CC: a user who is not on the task may still view a Finance batch document, whatever the task status
        const isCcViewer = !isOnTask && !!item.ProcessID && !!item.ProcessID.Id &&
            await this.isFinCcViewer(sp, currentUser.Id, item.ProcessID.Id);

        // Assignment errors (and non-cancel status errors) take precedence
        if (!validationResult.isValid && validationResult.error && !isTaskCanceled && !isViewOnly && !isCcViewer) {
            throw this.createDialogError(validationResult.error.title, validationResult.error.message);
        }

        // 3b. Block if the parent process was canceled, even when the task is still Pending
        if (item.ProcessID && item.ProcessID.Id) {
            const cancelInfo = await this.getProcessCancelInfo(sp, item.ProcessID.Id);
            if (cancelInfo) {
                const dialog = this.getCanceledDialogContent(cancelInfo);
                throw this.createDialogError(dialog.title, dialog.message, dialog.details);
            }
        }

        let isAssigned = false;
        let isSecretary = false;

        // Check if current user is in AssignedTo
        if (Array.isArray(item.AssignedTo)) {
            isAssigned = item.AssignedTo.some(
                (u: any) => u.Id === currentUser.Id
            );
        } else if (item.AssignedTo) {
            isAssigned = item.AssignedTo.Id === currentUser.Id;
        }

        // Check if current user is in Secretary
        if (Array.isArray(item.Secretary)) {
            isSecretary = item.Secretary.some(
                (u: any) => u.Id === currentUser.Id
            );
        } else if (item.Secretary) {
            isSecretary = item.Secretary.Id === currentUser.Id;
        }

        const isSecretaryOnly = isSecretary && !isAssigned;

        if (!validationResult.isValid && validationResult.error && !isViewOnly && !isCcViewer) {
            throw this.createDialogError(validationResult.error.title, validationResult.error.message);
        }

        // 4. Check ProcessID exists
        if (!item.ProcessID || !item.ProcessID.Id) {
            throw new Error("Linked Document (ProcessID) not found.");
        }

        // 5. Fetch Source Item from Target List to get ProcessData and FileRef0
        const sourceItem = await sp.web.lists
            .getById(targetListId)
            .items.getById(item.ProcessID.Id)
            .select("ProcessData", "FileRef0", "HashHex", "isDownloadable")();

        // 6. Parse Process Data & Placeholders
        let assigneeName = "";
        let firstAssignedUserId: number | undefined = undefined;

        if (Array.isArray(item.AssignedTo) && item.AssignedTo.length > 0) {
            assigneeName = item.AssignedTo[0].Title;
            firstAssignedUserId = item.AssignedTo[0].Id;
        } else if (item.AssignedTo) {
            assigneeName = item.AssignedTo.Title;
            firstAssignedUserId = item.AssignedTo.Id;
        }

        const extractedPlaceholders = this.parseProcessData(
            sourceItem.ProcessData,
            assigneeName
        );
        const firstAssignee = Array.isArray(item.AssignedTo) ? item.AssignedTo[0] : item.AssignedTo;
        const remarks = this.parseRemarksInfo(sourceItem.ProcessData, firstAssignedUserId, firstAssignee ? firstAssignee.EMail : undefined);

        // 7. Validate File Reference
        const fileRef = sourceItem.FileRef0;

        if (!fileRef.toLowerCase().endsWith(".pdf")) {
            throw new Error("The linked item is not a PDF file.");
        }

        // 8. Fetch File Blob (Cross-Site Compatible)
        const blob = await this.fetchFileBlob(fileRef, context);
        const url = URL.createObjectURL(blob);

        // Parse isDownloadable: show download if not explicitly 'false'
        const isDownloadable = sourceItem.isDownloadable !== 'false';

        return {
            fileUrl: url,
            placeholders: extractedPlaceholders,
            serverRelativeUrl: fileRef,
            processId: item.ProcessID.Id,
            processTitle: item.ProcessID.Title,
            hashHex: sourceItem.HashHex,
            firstAssignedUserId: firstAssignedUserId,
            signerName: assigneeName,
            isDownloadable: isDownloadable,
            isSecretaryOnly: isSecretaryOnly,
            taskStatus: item.Status,
            isCcViewer: isCcViewer,
            remarksArea: remarks.area,
            remarksLabel: remarks.label,
        };
    }

    /**
     * Remarks area (ProcessData.RemarksArea) and the approval-box cell label of the given approver
     * (ProcessSignature[].RemarksLabel), matched by user ID, else by email (IDs can differ between sites).
     * Both are undefined for requests without a remarks row or unreadable data.
     */
    public static parseRemarksInfo(processData: string, approverUserId: number | undefined, approverEmail?: string): { area?: IRemarksArea; label?: string } {
        if (!processData) return {};
        try {
            const parsed = JSON.parse(processData);
            const a = parsed.RemarksArea;
            const valid = a && [a.PageNo, a.Left, a.Top, a.Width, a.Height, a.FontSize].every((v: unknown) => typeof v === "number" && isFinite(v as number));
            const signers: { userId?: number; emailApprover?: string; RemarksLabel?: string }[] = Array.isArray(parsed.ProcessSignature) ? parsed.ProcessSignature : [];
            const email = (approverEmail || "").toLowerCase();
            const signer = signers.filter(s => approverUserId !== undefined && s.userId === approverUserId)[0] ||
                (email ? signers.filter(s => (s.emailApprover || "").toLowerCase() === email)[0] : undefined);
            return {
                area: valid && a.Width > 0 && a.Height > 0 && a.FontSize > 0 ? a as IRemarksArea : undefined,
                label: signer && signer.RemarksLabel ? signer.RemarksLabel : undefined
            };
        } catch (err) {
            console.warn("Could not read the remarks area from ProcessData.", err);
            return {};
        }
    }

    /**
     * Current remarks state of a process (Process list column RemarksData). An empty column gives a fresh state.
     * Throws when the request fails (e.g. the RemarksData column does not exist), so no remark is written
     * without its position being tracked.
     *
     * @param sp - Initialized SPFI object (eSign site)
     * @param processId - ID of the item in the Process list
     */
    public static async getRemarksState(sp: SPFI, processId: number): Promise<IRemarksState> {
        const item: { RemarksData?: string } = await sp.web.lists.getByTitle(LIST_PROCESS).items
            .getById(processId)
            .select("RemarksData")();
        const fresh: IRemarksState = { mainLinesUsed: 0, entries: [] };
        if (!item.RemarksData) return fresh;
        try {
            const parsed = JSON.parse(item.RemarksData) as IRemarksState;
            return {
                mainLinesUsed: Number(parsed.mainLinesUsed) || 0,
                annexPage: parsed.annexPage ? Number(parsed.annexPage) : undefined,
                annexLinesUsed: parsed.annexLinesUsed ? Number(parsed.annexLinesUsed) : undefined,
                entries: Array.isArray(parsed.entries) ? parsed.entries : []
            };
        } catch {
            throw new Error("RemarksData of this request is not valid JSON.");
        }
    }

    /**
     * Saves the remarks state of a process (Process list column RemarksData).
     *
     * @param sp - Initialized SPFI object (eSign site)
     * @param processId - ID of the item in the Process list
     * @param state - State returned by PdfUtils.writeRemark
     */
    public static async saveRemarksState(sp: SPFI, processId: number, state: IRemarksState): Promise<void> {
        await sp.web.lists.getByTitle(LIST_PROCESS).items.getById(processId).update({ RemarksData: JSON.stringify(state) });
    }

    /**
     * True when the user holds the FIN_CC role in the Approval Map and the process is a Finance batch
     * (non-empty BatchId, file under a Finance library). Errors (e.g. a missing Role or BatchId column) return false.
     *
     * @param sp - Initialized SPFI object (eSign site: Approval Map and Approvals Process)
     * @param userId - SharePoint user ID of the current user on the eSign site
     * @param processId - ID of the item in the Process list
     */
    public static async isFinCcViewer(sp: SPFI, userId: number, processId: number): Promise<boolean> {
        try {
            const [hasRole, process] = await Promise.all([
                this.hasFinCcRole(sp, userId),
                sp.web.lists.getByTitle(LIST_PROCESS).items
                    .getById(processId)
                    .select("BatchId", "FileRef0")() as Promise<{ BatchId?: string; FileRef0?: string }>
            ]);
            return hasRole && !!(process.BatchId || "").trim() && isFinancePath(process.FileRef0 || "");
        } catch (err) {
            console.warn(`Could not check the ${FIN_CC_ROLE} role for process ${processId}.`, err);
            return false;
        }
    }

    /**
     * True when the user has an Approval Map row with Role = FIN_CC (Official = the user).
     * Errors (e.g. a missing Role column) return false.
     *
     * @param sp - Initialized SPFI object (eSign site)
     * @param userId - SharePoint user ID of the user on the eSign site
     */
    public static async hasFinCcRole(sp: SPFI, userId: number): Promise<boolean> {
        try {
            const rows: { Id: number }[] = await sp.web.lists.getByTitle(LIST_APPROVAL_MAP).items
                .select("Id", "Official/Id")
                .expand("Official")
                .filter(`Role eq '${escapeODataString(FIN_CC_ROLE)}' and Official/Id eq ${userId}`)
                .top(1)();
            return rows.length > 0;
        } catch (err) {
            console.warn(`Could not check the ${FIN_CC_ROLE} role.`, err);
            return false;
        }
    }

    /**
     * BatchId of each given process that has one. Errors (e.g. a missing BatchId column) return an empty map,
     * so callers simply show no batch information.
     *
     * @param sp - Initialized SPFI object (eSign site)
     * @param processIds - IDs of items in the Process list
     */
    public static async getBatchIdsForProcesses(sp: SPFI, processIds: number[]): Promise<Map<number, string>> {
        const map = new Map<number, string>();
        const ids = processIds.filter((id, index) => !!id && processIds.indexOf(id) === index);
        if (ids.length === 0) return map;
        try {
            const results = await Promise.all(chunk(ids, BATCH_FILTER_CHUNK_SIZE).map(group =>
                sp.web.lists.getByTitle(LIST_PROCESS).items
                    .select("Id", "BatchId")
                    .filter(group.map(id => `Id eq ${id}`).join(" or "))
                    .top(BATCH_QUERY_TOP)() as Promise<{ Id: number; BatchId?: string }[]>
            ));
            results.forEach(items => items.forEach(p => {
                const batchId = (p.BatchId || "").trim();
                if (batchId) map.set(p.Id, batchId);
            }));
        } catch (err) {
            console.warn("Could not read BatchId for the listed processes.", err);
        }
        return map;
    }

    /**
     * Approval progress of each given process, from its tasks: current step (StepApprover of the Pending task),
     * total steps, approved count, who it is waiting for, and a task to open. Errors return an empty map.
     *
     * @param sp - Initialized SPFI object (eSign site)
     * @param processIds - IDs of items in the Process list
     */
    public static async getProcessProgress(sp: SPFI, processIds: number[]): Promise<Map<number, IProcessProgress>> {
        const map = new Map<number, IProcessProgress>();
        const ids = processIds.filter((id, index) => !!id && processIds.indexOf(id) === index);
        if (ids.length === 0) return map;

        interface IProgressTaskRow {
            Id: number;
            Created: string;
            Status: string;
            StepApprover?: number | string;
            TotalApprover?: number | string;
            ProcessID?: IPersonRef;
            AssignedTo?: { Title?: string } | { Title?: string }[];
        }

        try {
            const results = await Promise.all(chunk(ids, BATCH_FILTER_CHUNK_SIZE).map(group =>
                sp.web.lists.getByTitle(LIST_TASKS).items
                    .select("Id", "Created", "Status", "StepApprover", "TotalApprover", "ProcessID/Id", "AssignedTo/Title")
                    .expand("ProcessID", "AssignedTo")
                    .filter(group.map(id => `ProcessID/Id eq ${id}`).join(" or "))
                    .orderBy("Created", true)
                    .top(BATCH_QUERY_TOP)() as Promise<IProgressTaskRow[]>
            ));

            const toNumber = (v: number | string | undefined): number | undefined => {
                const n = typeof v === "number" ? v : parseInt(v || "", 10);
                return isNaN(n) ? undefined : n;
            };

            const pendingChosen = new Set<number>();
            results.forEach(items => items.forEach(t => {
                if (!t.ProcessID || !t.ProcessID.Id) return;
                const progress = map.get(t.ProcessID.Id) || { approvedCount: 0, waitingFor: [] };
                const total = toNumber(t.TotalApprover);
                if (total !== undefined) progress.totalSteps = Math.max(progress.totalSteps || 0, total);
                if (t.Status === "Approved") progress.approvedCount++;
                if (t.Status === "Pending") {
                    const step = toNumber(t.StepApprover);
                    if (step !== undefined && (progress.step === undefined || step < progress.step)) progress.step = step;
                    const assignee = Array.isArray(t.AssignedTo) ? t.AssignedTo[0] : t.AssignedTo;
                    if (assignee && assignee.Title && progress.waitingFor.indexOf(assignee.Title) === -1) progress.waitingFor.push(assignee.Title);
                    // Earliest Pending task wins (rows are ordered by Created ascending)
                    if (!pendingChosen.has(t.ProcessID.Id)) { progress.openTaskId = t.Id; pendingChosen.add(t.ProcessID.Id); }
                } else if (!pendingChosen.has(t.ProcessID.Id)) {
                    progress.openTaskId = t.Id; // latest non-Pending task until a Pending one is found
                }
                map.set(t.ProcessID.Id, progress);
            }));
        } catch (err) {
            console.warn("Could not read approval progress for the listed processes.", err);
        }
        return map;
    }

    /**
     * Finance batches that still have at least one Processing document, for the FIN_CC overview.
     * Every document of such a batch is returned (also those already completed), ordered by Id;
     * batches are ordered newest first. Throws on query errors.
     *
     * @param sp - Initialized SPFI object (eSign site)
     */
    public static async getActiveFinanceBatches(sp: SPFI): Promise<ICcBatch[]> {
        const active: { BatchId?: string; FileRef0?: string }[] = await sp.web.lists.getByTitle(LIST_PROCESS).items
            .select("BatchId", "FileRef0")
            .filter("Status eq 'Processing'")
            .top(BATCH_QUERY_TOP)();

        const batchIds: string[] = [];
        active.forEach(p => {
            const batchId = (p.BatchId || "").trim();
            if (batchId && isFinancePath(p.FileRef0 || "") && batchIds.indexOf(batchId) === -1) batchIds.push(batchId);
        });
        if (batchIds.length === 0) return [];

        const results = await Promise.all(chunk(batchIds, BATCH_FILTER_CHUNK_SIZE).map(group =>
            sp.web.lists.getByTitle(LIST_PROCESS).items
                .select("Id", "Title", "Status", "Created", "FileRef0", "BatchId", "Requestor/Id", "Requestor/Title")
                .expand("Requestor")
                .filter(group.map(id => `BatchId eq '${escapeODataString(id)}'`).join(" or "))
                .orderBy("Id", true)
                .top(BATCH_QUERY_TOP)() as Promise<(ICcBatchDocument & { BatchId?: string })[]>
        ));

        const byBatch = new Map<string, ICcBatchDocument[]>();
        results.forEach(items => items.forEach(({ BatchId, ...doc }) => {
            const batchId = (BatchId || "").trim();
            if (!batchId) return;
            const docs = byBatch.get(batchId) || [];
            docs.push(doc);
            byBatch.set(batchId, docs);
        }));

        const batches: ICcBatch[] = [];
        byBatch.forEach((documents, batchId) => {
            documents.sort((a, b) => a.Id - b.Id);
            const first = documents[0];
            batches.push({
                batchId,
                documents,
                requestorName: first.Requestor ? first.Requestor.Title : "",
                created: first.Created
            });
        });
        return batches.sort((a, b) => Date.parse(b.created) - Date.parse(a.created));
    }

    /** True for task statuses that can be opened view-only (Approved, Rejected). */
    public static isCompletedTaskStatus(status: string | undefined): boolean {
        return status === 'Approved' || status === 'Rejected';
    }

    /**
     * Validates task access based on status and assignment
     * 
     * @param item - Task item from SharePoint
     * @param currentUser - Current user object
     * @returns Validation result with error details if invalid
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    public static validateTaskAccess(item: any, currentUser: any): IAccessValidationResult {
        // Check 1: Assignment validation
        let isAssigned = false;
        let isSecretary = false;

        // Check if current user is in AssignedTo   
        if (Array.isArray(item.AssignedTo)) {
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            isAssigned = item.AssignedTo.some((u: any) => u.Id === currentUser.Id);
        } else if (item.AssignedTo) {
            isAssigned = item.AssignedTo.Id === currentUser.Id;
        }

        // Check if current user is in Secretary
        if (Array.isArray(item.Secretary)) {
            isSecretary = item.Secretary.some((u: any) => u.Id === currentUser.Id);
        } else if (item.Secretary) {
            isSecretary = item.Secretary.Id === currentUser.Id;
        }



        if (!isAssigned && !isSecretary) {
            return {
                isValid: false,
                error: {
                    title: "Access Denied",
                    message: "You are not authorized to review this document."
                }
            };
        }

        // Check 2: Status validation
        if (item.Status !== 'Pending') {
            let title = "Access Denied";
            let message = "This document cannot be accessed.";

            if (this.isCompletedTaskStatus(item.Status)) {
                return { isValid: false, error: this.getCompletedTaskError(item.Status) };
            } else if (item.Status === 'Canceled') {
                title = "Cancelled";
                message = "This request has been cancelled by the requestor/system.";
            } else if (item.Status === 'Expired') {
                title = "Expired";
                message = "This request has expired.";
            }

            return {
                isValid: false,
                error: { title, message }
            };
        }

        return { isValid: true };
    }

    /** "Action Already Taken" dialog content for an Approved or Rejected task. */
    public static getCompletedTaskError(status: string): { title: string; message: string } {
        return { title: "Action Already Taken", message: `This document has already been ${status.toLowerCase()}.` };
    }

    /**
     * Checks whether a process has been canceled
     *
     * @param sp - Initialized SPFI object (eSign site)
     * @param processId - ID of the item in the Process list
     * @returns Cancel info if the process is canceled, otherwise undefined
     */
    public static async getProcessCancelInfo(sp: SPFI, processId: number): Promise<IProcessCancelInfo | undefined> {
        const process = await sp.web.lists.getByTitle(LIST_PROCESS).items
            .getById(processId)
            .select("Status", "Modified", "Notes", "FileRef0", "Requestor/Title")
            .expand("Requestor")();

        if (process.Status !== 'Canceled') {
            return undefined;
        }

        const notes: string = (process.Notes || "").trim();
        // The Initiate flow (older versions) writes "initiate not found" without the system prefix
        const isFlowNotFound = notes.toLowerCase() === FLOW_NOT_FOUND_NOTE;
        const isSystemCancel = notes.indexOf(SYSTEM_CANCEL_PREFIX) === 0 || isFlowNotFound;

        return {
            documentName: process.FileRef0 ? process.FileRef0.split('/').pop() : "Document",
            canceledBy: isSystemCancel ? "System" : (process.Requestor ? process.Requestor.Title : "Requestor"),
            canceledOn: new Date(process.Modified).toLocaleString('en-GB', {
                day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit'
            }),
            isSystemCancel: isSystemCancel,
            reason: isFlowNotFound
                ? "Document not found when the request was started (moved, renamed or deleted)"
                : isSystemCancel ? notes.substring(SYSTEM_CANCEL_PREFIX.length).trim() : undefined,
            explanation: explainCancel(notes)
        };
    }

    /**
     * Builds the blocking dialog content for a canceled request
     *
     * @param info - Cancel info from getProcessCancelInfo
     * @param interruptedAction - Set when the cancel happened while the approver was submitting
     */
    public static getCanceledDialogContent(
        info: IProcessCancelInfo,
        interruptedAction?: 'approval' | 'rejection'
    ): ICanceledDialogContent {
        const canceledByText = info.isSystemCancel ? "by the system" : "by the requestor";
        const message = interruptedAction
            ? `This request was canceled ${canceledByText} while you were reviewing it. Your ${interruptedAction} was not saved.`
            : `This request has been canceled ${canceledByText}. You no longer need to review or sign this document.`;

        const details: IDialogDetail[] = [
            { label: "Document", value: info.documentName },
            { label: "Canceled by", value: info.canceledBy },
            { label: "Canceled on", value: info.canceledOn }
        ];
        if (info.explanation) {
            details.push({ label: "Reason", value: info.explanation.title });
            details.push({ label: "What happened", value: info.explanation.whatHappened });
            details.push({ label: "What to do", value: info.explanation.forApprover });
        } else if (info.reason) {
            details.push({ label: "Reason", value: info.reason });
        }

        return { title: "Request Canceled", message, details };
    }

    /**
     * Creates an error that the form shows in its blocking dialog
     */
    private static createDialogError(title: string, message: string, details?: IDialogDetail[]): Error {
        const error = new Error(message) as Error & {
            title?: string;
            details?: IDialogDetail[];
        };
        error.title = title;
        error.details = details;
        return error;
    }

    /**
     * Parses ProcessData JSON and extracts signature placeholders
     * 
     * @param processData - JSON string containing process signature data
     * @param assigneeName - Name of the assigned user to match
     * @returns Array of signature placeholders
     */
    public static parseProcessData(
        processData: string,
        assigneeName: string
    ): ISignaturePlaceholder[] {
        if (!processData) {
            return [];
        }

        try {
            const parsed = JSON.parse(processData);

            if (parsed.ProcessSignature && Array.isArray(parsed.ProcessSignature)) {
                // Relaxed matching: check if JSON name includes SP name or vice versa (case-insensitive)
                // eslint-disable-next-line @typescript-eslint/no-explicit-any
                const matchingSignature = parsed.ProcessSignature.find((sig: any) => {
                    const jsonName = (sig.displayNameApprover || "").toLowerCase();
                    const spName = (assigneeName || "").toLowerCase();
                    return jsonName.includes(spName) || spName.includes(jsonName);
                });

                if (matchingSignature &&
                    matchingSignature.Placeholder &&
                    Array.isArray(matchingSignature.Placeholder)) {

                    // eslint-disable-next-line @typescript-eslint/no-explicit-any
                    return matchingSignature.Placeholder.map((p: any) => ({
                        page: p.PageNo,
                        x: p.Left / 100, // Convert % to 0-1
                        y: p.Top / 100,
                        width: p.Width / 100,
                        height: p.Height / 100,
                        type: Number(p.PlaceType) === 2 ? 'initial' : 'signature',
                        approverName: p.displayName || matchingSignature.displayNameApprover,
                        includeName: String(p.CheckListName).toLowerCase() === 'true',
                        includeDate: String(p.ChecklistDate).toLowerCase() === 'true',
                        includeBadge: String(p.CheckListBadge).toLowerCase() === 'true',
                        badgeNumber: p.BadgeNumber || matchingSignature.badgeNumberApprover || ""
                    }));
                }
            }
        } catch (parseErr) {
            console.error("Error parsing ProcessData:", parseErr);
        }

        return [];
    }

    /**
     * Fetches file blob from SharePoint, handling cross-site scenarios
     * 
     * @param fileRef - Server relative URL of the file
     * @param context - Form Customizer context
     * @returns Promise resolving to file Blob
     */
    public static async fetchFileBlob(
        fileRef: string,
        context: FormCustomizerContext
    ): Promise<Blob> {
        // FileRef might be in another site (e.g., /sites/DMS/... or /gensys/SiteName/...)
        // Use helper function to determine correct site URL
        const siteUrl = getSiteUrlFromPath(fileRef);

        const targetWeb = Web(siteUrl).using(SPFx(context));
        const blob = await targetWeb.getFileByServerRelativePath(fileRef).getBlob();

        return blob;
    }

    /**
     * Fetches signature log data (Process info + History tasks)
     * 
     * @param fileRef - Server relative URL of the file
     * @param sp - Initialized SPFI object
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    public static async getSignatureLogData(fileRef: string, sp: SPFI, context: any): Promise<any> {
        let currentHash = "";

        // 1. Generate hash of the current file content to find the matching process item
        try {
            // Handle cross-site file params using helper function
            const siteUrl = getSiteUrlFromPath(fileRef);
            const targetWeb = Web(siteUrl).using(SPFx(context));

            const blob = await targetWeb.getFileByServerRelativePath(fileRef).getBlob();
            currentHash = await generatePDFHash(blob);

        } catch (hashErr) {
            console.error("Error generating hash for log verification", hashErr);
            // If hash fails, we can only rely on FileRef, so we proceed but maybe mark hash match as uncertain?
            // For now, if hash generation fails, we might treat currentHash as empty string.
        }

        // 2. Get Process Item by FileRef
        const processItems = await sp.web.lists.getByTitle(LIST_PROCESS).items
            .select("Id", "Title", "Status", "Created", "Requestor/Title", "Requestor/EMail", "FileRef0", "HashHex", "ProcessData", "Notes")
            .expand("Requestor")
            .filter(`FileRef0 eq '${fileRef.replace(/'/g, "''")}'`)
            .orderBy("Created", false)(); // Fetch all matching revisions


        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        let processItem: any = null;
        let isHashMatch = true;
        let isFilenameChanged = false;

        // Logic Check
        if (processItems.length > 0) {
            // Case 1 & 2: Found by FileRef (Same FileRef)
            // processItems is already ordered by Created desc, so [0] is the latest
            processItem = processItems[0];

            if (currentHash && processItem.HashHex !== currentHash) {
                isHashMatch = false; // Case 2: Hash Mismatch -> Content Changed ("isi document berubah")
                console.warn("Hash Mismatch! The file content does not match the latest approval record.");
            } else {
                isHashMatch = true; // Case 1: Hash Match -> All good
            }
        } else if (currentHash) {
            // Case 3: Not found by FileRef, try finding by Hash (FileRef Changed -> "nama document berubah")
            const hashItems = await sp.web.lists.getByTitle(LIST_PROCESS).items
                .select("Id", "Title", "Status", "Created", "Requestor/Title", "Requestor/EMail", "FileRef0", "HashHex", "ProcessData", "Notes")
                .expand("Requestor")
                .filter(`HashHex eq '${currentHash}'`)
                .orderBy("Created", false)();

            if (hashItems.length > 0) {
                processItem = hashItems[0]; // Take the latest consistent with this content
                isFilenameChanged = true; // "nama document berubah"
                isHashMatch = true; // Content matches (since we searched by hash)
                console.warn("Filename Mismatch! The document content matches a record with a different name/path.");
            }
        }

        if (!processItem) {
            return null;
        }

        // 3. Get Related Tasks
        try {
            const tasks = await sp.web.lists.getByTitle(LIST_TASKS).items
                .select(
                    "Id",
                    "Title",
                    "Status",
                    "Created",
                    "Modified",
                    "AssignedTo/Title",
                    "Comments",
                    "ResponseData",
                    "ProcessID/Id",
                    "StepApprover",
                    "TotalApprover"
                )
                .expand("AssignedTo", "ProcessID")
                .filter(`ProcessID/Id eq ${processItem.Id}`)
                .orderBy("Created", true)();

            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            const logTasks: any[] = tasks.map(t => {
                    let assignees = [];
                    if (Array.isArray(t.AssignedTo)) {
                        // eslint-disable-next-line @typescript-eslint/no-explicit-any
                        assignees = t.AssignedTo.map((u: any) => ({ title: u.Title, id: u.Id }));
                    } else if (t.AssignedTo) {
                        assignees = [{ title: t.AssignedTo.Title, id: t.AssignedTo.Id }];
                    }

                    return {
                        assignedTo: assignees,
                        type: "Sign", // Default to Sign for now
                        step: t.StepApprover,
                        totalSteps: t.TotalApprover,

                        status: t.Status,
                        createdOn: t.Created,
                        completedOn: decisionTime(t) || null,
                        comments: t.Comments
                    };
                });

            return {
                process: {
                    ...processItem,
                    OriginFilename: processItem.FileRef0 ? processItem.FileRef0.split('/').pop() : "Unknown.pdf"
                },
                isHashMatch: isHashMatch,
                isFilenameChanged: isFilenameChanged,
                // Approvers whose turn has not come yet follow as "Waiting" rows
                tasks: this.withRouteTotal(logTasks, processItem.ProcessData)
                    .concat(this.getUpcomingLogSteps(processItem.ProcessData, logTasks, processItem.Status))
            };
        } catch (err) {
            console.error("Error fetching tasks for log:", err);
            // Return process info even if tasks fail
            return {
                process: {
                    ...processItem,
                    OriginFilename: processItem.FileRef0 ? processItem.FileRef0.split('/').pop() : "Unknown.pdf"
                },
                isHashMatch: isHashMatch,
                isFilenameChanged: isFilenameChanged,
                tasks: []
            };
        }
    }

    /**
     * Shows each log row against the current route length (ProcessData.ProcessSignature), so earlier tasks read
     * "1 of 2" after an approver was removed; a row past the route (a removed, canceled step) keeps its own step.
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    private static withRouteTotal(logTasks: any[], processData: string): any[] {
        let routeLength = 0;
        try {
            const signers = JSON.parse(processData || '').ProcessSignature;
            routeLength = Array.isArray(signers) ? signers.length : 0;
        } catch {
            routeLength = 0;
        }
        if (!routeLength) return logTasks;
        return logTasks.map(t => ({ ...t, totalSteps: Math.max(routeLength, parseInt(String(t.step), 10) || 0) }));
    }

    /**
     * Approvers of a Processing request whose task is not created yet, as "Waiting" log rows: every step
     * after the highest step that already has a task, in ProcessData.ProcessSignature order (step N =
     * ProcessSignature[N - 1]). Returns [] for other statuses or unreadable ProcessData.
     *
     * @param processData - ProcessData JSON of the process
     * @param logTasks - Log rows of the existing tasks (step / totalSteps)
     * @param processStatus - Status of the process
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    private static getUpcomingLogSteps(processData: string, logTasks: any[], processStatus: string): any[] {
        if (processStatus !== 'Processing' || !processData) return [];
        try {
            const signers: { displayNameApprover?: string }[] = JSON.parse(processData).ProcessSignature || [];
            if (!Array.isArray(signers) || signers.length === 0) return [];

            const toNumber = (v: unknown): number => parseInt(String(v), 10) || 0;
            const lastStep = logTasks.reduce((max: number, t) => Math.max(max, toNumber(t.step)), 0);
            // The route in ProcessData is current (Manage Approvers rewrites it); older tasks keep their original total
            const total = signers.length;

            const rows = [];
            for (let step = lastStep + 1; step <= Math.min(total, signers.length); step++) {
                rows.push({
                    assignedTo: [{ title: signers[step - 1].displayNameApprover || 'Approver', id: 0 }],
                    type: "Sign",
                    step,
                    totalSteps: total,
                    status: 'Waiting',
                    createdOn: null,
                    completedOn: null,
                    comments: '',
                    isUpcoming: true
                });
            }
            return rows;
        } catch (err) {
            console.warn("Could not read upcoming approvers from ProcessData.", err);
            return [];
        }
    }

    /**
     * Fetches a process by its unique Title (code)
     * @param uniqueCode - The unique code (Title) to search for
     * @param sp - Initialized SPFI object
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    public static async getProcessByUniqueCode(uniqueCode: string, sp: SPFI): Promise<any> {
        const items = await sp.web.lists.getByTitle(LIST_PROCESS).items
            .select("Id", "Title", "FileRef0", "Status", "Created", "Requestor/Title")
            .expand("Requestor")
            .filter(`Title eq '${uniqueCode}'`)
            .top(1)();

        return items.length > 0 ? items[0] : null;
    }

    /**
     * Fetches only the HashHex for a given process code
     * @param uniqueCode - The unique code (Title) to search for
     * @param sp - Initialized SPFI object
     * @returns The HashHex string or null if not found
     */
    public static async getProcessHashByCode(uniqueCode: string, sp: SPFI): Promise<string | undefined> {
        const items = await sp.web.lists.getByTitle(LIST_PROCESS).items
            .select("HashHex")
            .filter(`Title eq '${uniqueCode}'`)
            .top(1)();

        return items.length > 0 ? items[0].HashHex : undefined;
    }

    /**
     * Fetches process items matching a given hash
     * @param hashHex - The hash to search for
     * @param sp - Initialized SPFI object
     * @returns The most recent process item matching the hash, or null
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    public static async getProcessByHash(hashHex: string, sp: SPFI): Promise<any> {
        const items = await sp.web.lists.getByTitle(LIST_PROCESS).items
            .select("Id", "Title", "FileRef0", "Status", "Created", "Requestor/Title", "HashHex")
            .expand("Requestor")
            .filter(`HashHex eq '${hashHex}'`)
            .orderBy("Created", false)
            .top(1)();

        return items.length > 0 ? items[0] : null;
    }

    /**
     * Fetches all process items for a given file reference
     * @param fileRef - Server relative URL of the file
     * @param sp - Initialized SPFI object
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    public static async getProcessesByFileRef(fileRef: string, sp: SPFI): Promise<any[]> {
        return sp.web.lists.getByTitle(LIST_PROCESS).items
            .select("Id", "Title", "Status", "Created", "Requestor/Title", "Requestor/EMail", "FileRef0", "HashHex", "ProcessData", "Notes")
            .expand("Requestor")
            .filter(`FileRef0 eq '${fileRef.replace(/'/g, "''")}'`)
            .orderBy("Created", false)(); // Descending to see latest first
    }

    /**
     * Fetches all related process items matching either FileRef OR HashHex
     * @param fileRef - Server relative URL of the file
     * @param hashHex - Hash of the file content
     * @param sp - Initialized SPFI object
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    public static async getRelatedProcesses(fileRef: string, hashHex: string, sp: SPFI): Promise<any[]> {
        const promises = [];

        // 1. Fetch by FileRef
        if (fileRef) {
            promises.push(
                sp.web.lists.getByTitle(LIST_PROCESS).items
                    .select("Id", "Title", "Status", "Created", "Requestor/Title", "Requestor/EMail", "FileRef0", "HashHex", "ProcessData", "Notes")
                    .expand("Requestor")
                    .filter(`FileRef0 eq '${fileRef.replace(/'/g, "''")}'`)
                    .orderBy("Created", false)()
            );
        }

        // 2. Fetch by HashHex (if available)
        if (hashHex) {
            promises.push(
                sp.web.lists.getByTitle(LIST_PROCESS).items
                    .select("Id", "Title", "Status", "Created", "Requestor/Title", "Requestor/EMail", "FileRef0", "HashHex", "ProcessData", "Notes")
                    .expand("Requestor")
                    .filter(`HashHex eq '${hashHex}'`)
                    .orderBy("Created", false)()
            );
        }

        const results = await Promise.all(promises);

        // Flatten and deduplicate
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const allItems = results.reduce((acc, curr) => acc.concat(curr), []) as any[];

        // Deduplicate by Id
        const uniqueItems = uniqBy(allItems, 'Id');

        // Sort by Created descending
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        return uniqueItems.sort((a: any, b: any) => {
            return new Date(b.Created).getTime() - new Date(a.Created).getTime();
        });
    }

    /**
     * Fetches tasks for a specific process ID
     * @param processId - The ID of the process
     * @param sp - Initialized SPFI object
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    public static async getTasksByProcessId(processId: number, sp: SPFI): Promise<any[]> {
        return sp.web.lists.getByTitle(LIST_TASKS).items
            .select(
                "Id",
                "Title",
                "Status",
                "Created",
                "Modified",
                "AssignedTo/Title",
                "Comments",
                "ResponseData",
                "ProcessID/Id",
                "StepApprover",
                "TotalApprover"
            )
            .expand("AssignedTo", "ProcessID")
            .filter(`ProcessID/Id eq ${processId}`)
            .orderBy("Created", true)();
    }

    /**
     * Fetches pending tasks assigned to the current user
     * @param sp - Initialized SPFI object
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    public static async getPendingTasksForCurrentUser(sp: SPFI): Promise<any[]> {
        const currentUser = await sp.web.currentUser();

        // 1. Fetch Tasks
        const tasks = await sp.web.lists.getByTitle(LIST_TASKS).items
            .select(
                "Id",
                "Title",
                "Status",
                "Created",
                "ProcessID/Id",
                "ProcessID/Title",
                "ProcessID/FileRef0",
                "ProcessID/isDownloadable",
                "ProcessID/GUID",
                "AssignedTo/Title",
                "AssignedTo/Id",
                "StepApprover",
                "TotalApprover"
            )
            .expand("ProcessID", "AssignedTo")
            .filter(`Status eq 'Pending' and AssignedTo/Id eq ${currentUser.Id}`)
            .orderBy("Created", false)();

        if (tasks.length === 0) return [];

        // 2. Extract Unique Process IDs
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const processIds = [...new Set(tasks.map((t: any) => t.ProcessID ? t.ProcessID.Id : null).filter((id: any) => id !== null))];

        if (processIds.length === 0) return tasks;

        // 3. Fetch Process Details (Requestor)
        // Construct filter query: Id eq 1 or Id eq 2 ...
        // Batching might be better for many items, but for "My Pending Tasks" usually reasonable number.
        // We'll chunk if necessary or just fetch relevant ones. 
        // For simplicity/reliability, let's fetch by ID filter.

        const filterQuery = processIds.map(id => `Id eq ${id}`).join(' or ');

        const processes = await sp.web.lists.getByTitle(LIST_PROCESS).items
            .select("Id", "Requestor/Title", "FileRef0")
            .expand("Requestor")
            .filter(filterQuery)();

        // 4. Fetch actual File UniqueId for each process to support Embed.aspx
        const fileGuidsMap = new Map<number, string>();
        for (const p of processes) {
            if (p.FileRef0) {
                try {
                    // Fetch the file metadata using the file reference path
                    const siteUrl = getSiteUrlFromPath(p.FileRef0);
                    // Use PnPJS v3 isolated Web factory pattern pointing to the specific site
                    const targetWeb = Web([sp.web, siteUrl]);
                    const fileData = await targetWeb.getFileByServerRelativePath(p.FileRef0).select("UniqueId")();
                    fileGuidsMap.set(p.Id, fileData.UniqueId);
                } catch (err) {
                    console.warn(`Could not fetch UniqueId for file: ${p.FileRef0}`, err);
                }
            }
        }

        // 5. Map Process Info & File GUID back to Tasks
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const processMap = new Map(processes.map((p: any) => [p.Id, p]));

        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        return tasks.map((t: any) => {
            if (t.ProcessID && processMap.has(t.ProcessID.Id)) {
                return {
                    ...t,
                    ProcessID: {
                        ...t.ProcessID,
                        Requestor: processMap.get(t.ProcessID.Id).Requestor,
                        GUID: fileGuidsMap.get(t.ProcessID.Id) // Attach the real file GUID
                    }
                };
            }
            return t;
        });
    }

    /**
     * Approval history of a user: Approved and Rejected tasks where the user is the (first) approver or executed the
     * decision as a delegate, newest decision first (at most APPROVAL_HISTORY_TOP tasks). Requestor and current
     * document status come from the Process list; a failure there only leaves them empty.
     *
     * @param sp - Initialized SPFI object (eSign site)
     * @param userId - SharePoint user ID of the user on the eSign site
     */
    public static async getMyApprovalHistory(sp: SPFI, userId: number): Promise<IApprovalHistoryItem[]> {
        interface IHistoryTaskRow {
            Id: number;
            Status: string;
            Modified: string;
            Comments?: string;
            StepApprover?: number | string;
            TotalApprover?: number | string;
            ProcessID?: { Id: number; Title?: string; FileRef0?: string };
            AssignedTo?: { Id: number; Title?: string } | { Id: number; Title?: string }[];
            executedById?: { Id: number; Title?: string };
            ResponseData?: string;
        }

        const tasks: IHistoryTaskRow[] = await sp.web.lists.getByTitle(LIST_TASKS).items
            .select("Id", "Status", "Modified", "Comments", "ResponseData", "StepApprover", "TotalApprover",
                "ProcessID/Id", "ProcessID/Title", "ProcessID/FileRef0",
                "AssignedTo/Id", "AssignedTo/Title", "executedById/Id", "executedById/Title")
            .expand("ProcessID", "AssignedTo", "executedById")
            .filter(`(Status eq 'Approved' or Status eq 'Rejected') and (AssignedTo/Id eq ${userId} or executedById/Id eq ${userId})`)
            .orderBy("Modified", false)
            .top(APPROVAL_HISTORY_TOP)();

        const toNumber = (v: number | string | undefined): number | undefined => {
            const n = typeof v === "number" ? v : parseInt(v || "", 10);
            return isNaN(n) ? undefined : n;
        };

        const items: IApprovalHistoryItem[] = [];
        tasks.forEach(t => {
            if (!t.ProcessID || !t.ProcessID.Id) return;
            const primary = Array.isArray(t.AssignedTo) ? t.AssignedTo[0] : t.AssignedTo;
            const executor = t.executedById && t.executedById.Id ? t.executedById : undefined;
            const isPrimary = !!primary && primary.Id === userId;
            const executedByMe = !!executor && executor.Id === userId;
            // Only a secondary assignee whose decision someone else took: not this user's approval
            if (!isPrimary && !executedByMe) return;
            items.push({
                taskId: t.Id,
                processId: t.ProcessID.Id,
                processTitle: t.ProcessID.Title || "",
                fileRef: t.ProcessID.FileRef0 || "",
                decision: t.Status,
                decidedOn: decisionTime(t) || t.Modified,
                comments: t.Comments || "",
                step: toNumber(t.StepApprover),
                totalSteps: toNumber(t.TotalApprover),
                onBehalfOf: !isPrimary && primary ? primary.Title : undefined,
                decidedBy: isPrimary && executor && !executedByMe ? executor.Title : undefined,
                decidedByMe: executedByMe || (isPrimary && !executor)
            });
        });

        // Requestor, current document status and download setting of each process
        const ids = items.map(i => i.processId).filter((id, index, all) => all.indexOf(id) === index);
        try {
            const results = await Promise.all(chunk(ids, BATCH_FILTER_CHUNK_SIZE).map(group =>
                sp.web.lists.getByTitle(LIST_PROCESS).items
                    .select("Id", "Status", "isDownloadable", "Requestor/Title")
                    .expand("Requestor")
                    .filter(group.map(id => `Id eq ${id}`).join(" or "))
                    .top(BATCH_QUERY_TOP)() as Promise<{ Id: number; Status?: string; isDownloadable?: string; Requestor?: { Title?: string } }[]>
            ));
            const byId = new Map<number, { Status?: string; isDownloadable?: string; Requestor?: { Title?: string } }>();
            results.forEach(rows => rows.forEach(p => byId.set(p.Id, p)));
            items.forEach(i => {
                const p = byId.get(i.processId);
                if (!p) return;
                i.documentStatus = p.Status;
                i.requestorName = p.Requestor ? p.Requestor.Title : undefined;
                i.isDownloadable = p.isDownloadable !== "false";
            });
        } catch (err) {
            console.warn("Could not read process details for the approval history.", err);
        }
        return items;
    }

    /**
     * UniqueId of a file (for the view-only Embed.aspx link), or undefined when it cannot be read.
     *
     * @param sp - Initialized SPFI object
     * @param fileRef - Server-relative URL of the file
     */
    public static async getFileUniqueId(sp: SPFI, fileRef: string): Promise<string | undefined> {
        try {
            const file: { UniqueId: string } = await Web([sp.web, getSiteUrlFromPath(fileRef)]).getFileByServerRelativePath(fileRef).select("UniqueId")();
            return file.UniqueId;
        } catch (err) {
            console.warn(`Could not fetch UniqueId for file: ${fileRef}`, err);
            return undefined;
        }
    }

    /**
     * Fetches processing requests initiated by the current user
     * @param sp - Initialized SPFI object
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    public static async getMyProcessingRequests(sp: SPFI): Promise<any[]> {
        const currentUser = await sp.web.currentUser();

        return sp.web.lists.getByTitle(LIST_PROCESS).items
            .select(
                "Id",
                "Title",
                "Status",
                "Created",
                "FileRef0",
                "Requestor/Title",
                "Requestor/Id"
            )
            .expand("Requestor")
            .filter(`Status eq 'Processing' and Requestor/Id eq ${currentUser.Id}`)
            .orderBy("Created", false)();
    }

    /**
     * Reads BatchId and BatchMode of one process.
     * Kept separate from getFileAndMetadata so a missing BatchId column never breaks the single-document load.
     *
     * @param sp - Initialized SPFI object (eSign site)
     * @param processId - ID of the item in the Process list
     * @returns Batch info, or undefined when the column is missing, the value is empty, or the request fails
     */
    public static async getBatchInfo(sp: SPFI, processId: number): Promise<IBatchInfo | undefined> {
        try {
            const process: { BatchId?: string; BatchMode?: string } = await sp.web.lists
                .getByTitle(LIST_PROCESS).items
                .getById(processId)
                .select("BatchId", "BatchMode")();

            const batchId = (process.BatchId || "").trim();
            if (!batchId) {
                return undefined;
            }

            return { batchId, batchMode: (process.BatchMode || "").trim() };
        } catch (err) {
            console.warn(`Could not read BatchId for process ${processId}; using single-document mode.`, err);
            return undefined;
        }
    }

    /**
     * Fetches all Process items of a batch, ordered by Id ascending.
     * Throws when the request fails (e.g. the BatchId column does not exist); callers fall back to single-document mode.
     *
     * @param sp - Initialized SPFI object (eSign site)
     * @param batchId - BatchId value shared by the batch processes
     */
    public static async getBatchProcesses(sp: SPFI, batchId: string): Promise<IBatchProcess[]> {
        const items: IBatchProcess[] = await sp.web.lists.getByTitle(LIST_PROCESS).items
            .select("Id", "Title", "FileRef0", "Status", "BatchMode")
            .filter(`BatchId eq '${escapeODataString(batchId)}'`)
            .orderBy("Id", true)
            .top(BATCH_QUERY_TOP)();

        return items.map(p => ({
            Id: p.Id,
            Title: p.Title,
            FileRef0: p.FileRef0,
            Status: p.Status,
            BatchMode: p.BatchMode || undefined
        }));
    }

    /**
     * Fetches tasks of any status in the Tasks list for the given processes where the current user
     * is in AssignedTo or Secretary, so tabs already Approved, Rejected, or Canceled are shown too.
     * Process IDs are chunked into "ProcessID/Id eq a or ..." filters.
     *
     * @param sp - Initialized SPFI object
     * @param tasksListId - ID of the Tasks list (form context list)
     * @param processIds - Process IDs of the batch
     * @param currentUserId - SharePoint user ID of the current user
     * @param includeOthers - FIN_CC viewer: for a process without a task of the user, return every task of that process
     */
    public static async getUserTasksForProcesses(
        sp: SPFI,
        tasksListId: string,
        processIds: number[],
        currentUserId: number,
        includeOthers: boolean = false
    ): Promise<IBatchTaskRow[]> {
        const uniqueIds = processIds.filter((id, index) => !!id && processIds.indexOf(id) === index);
        if (uniqueIds.length === 0) {
            return [];
        }

        interface ITaskQueryRow {
            Id: number;
            Created: string;
            Status: string;
            ProcessID?: IPersonRef;
            AssignedTo?: IPersonRef | IPersonRef[];
            Secretary?: IPersonRef | IPersonRef[];
        }

        const groups = chunk(uniqueIds, BATCH_FILTER_CHUNK_SIZE);
        const results = await Promise.all(groups.map(group => {
            const processFilter = group.map(id => `ProcessID/Id eq ${id}`).join(" or ");
            return sp.web.lists.getById(tasksListId).items
                .select("Id", "Created", "Status", "ProcessID/Id", "AssignedTo/Id", "Secretary/Id")
                .expand("ProcessID", "AssignedTo", "Secretary")
                .filter(processFilter)
                .top(BATCH_QUERY_TOP)() as Promise<ITaskQueryRow[]>;
        }));

        const rows: IBatchTaskRow[] = [];
        const otherRows: IBatchTaskRow[] = [];
        results.forEach(items => {
            items.forEach(t => {
                if (!t.ProcessID || !t.ProcessID.Id) return;
                const row: IBatchTaskRow = { Id: t.Id, Created: t.Created, Status: t.Status, ProcessId: t.ProcessID.Id };
                if (personFieldContains(t.AssignedTo, currentUserId) || personFieldContains(t.Secretary, currentUserId)) rows.push(row);
                else if (includeOthers) otherRows.push(row);
            });
        });
        // The user's own task wins for its process; other users' tasks only fill processes without one.
        const ownProcessIds = new Set(rows.map(r => r.ProcessId));
        return rows.concat(otherRows.filter(r => !ownProcessIds.has(r.ProcessId)));
    }

    /**
     * Batch discovery for an entry task: getBatchInfo → getBatchProcesses →
     * getUserTasksForProcesses → buildBatchTabs. Returns undefined when the process has
     * no BatchId or when `isStale()` reports that the result is no longer wanted.
     * Query errors are thrown; the caller stays in single-document mode.
     *
     * @param sp - SPFI used for the entry load (Approvals Process and Tasks list)
     * @param tasksListId - ID of the Tasks list (form context list)
     * @param entryProcessId - Process ID of the entry task
     * @param entryTaskId - ID of the entry task
     * @param isStale - Checked after each request
     * @param asCcViewer - FIN_CC viewer: every document of the batch gets a tab, not only those with a task of the user
     */
    public static async discoverBatch(
        sp: SPFI,
        tasksListId: string,
        entryProcessId: number,
        entryTaskId: number,
        isStale: () => boolean,
        asCcViewer: boolean = false
    ): Promise<IBatchDiscoveryResult | undefined> {
        const batchInfo = await this.getBatchInfo(sp, entryProcessId);
        if (!batchInfo || isStale()) return undefined;

        const processes = await this.getBatchProcesses(sp, batchInfo.batchId);
        if (isStale()) return undefined;

        // SharePoint user ID on the Tasks list site, as compared by validateTaskAccess.
        const currentUser = await sp.web.currentUser();
        if (isStale()) return undefined;

        const tasks = await this.getUserTasksForProcesses(sp, tasksListId, processes.map(p => p.Id), currentUser.Id, asCcViewer);
        if (isStale()) return undefined;

        const entryProcess = processes.find(p => p.Id === entryProcessId);
        return {
            tabs: buildBatchTabs(processes, tasks, entryTaskId),
            batchMode: batchInfo.batchMode || (entryProcess && entryProcess.BatchMode) || ""
        };
    }

    /**
     * Re-reads one task and its process status (used when returning to a tab).
     *
     * @param sp - Initialized SPFI object
     * @param tasksListId - ID of the Tasks list (form context list)
     * @param taskId - ID of the task item
     * @returns Task status, process ID and status, and the validateTaskAccess error if access is no longer valid
     */
    public static async getTaskStatusSnapshot(sp: SPFI, tasksListId: string, taskId: number): Promise<ITaskStatusSnapshot> {
        const [item, currentUser] = await Promise.all([
            sp.web.lists.getById(tasksListId).items
                .getById(taskId)
                .select("Status", "ProcessID/Id", "AssignedTo/Id", "Secretary/Id")
                .expand("ProcessID", "AssignedTo", "Secretary")(),
            sp.web.currentUser()
        ]);

        const processId: number = item.ProcessID && item.ProcessID.Id ? item.ProcessID.Id : 0;
        let processStatus = "";
        if (processId) {
            const process: { Status?: string } = await sp.web.lists.getByTitle(LIST_PROCESS).items
                .getById(processId)
                .select("Status")();
            processStatus = process.Status || "";
        }

        const validation = this.validateTaskAccess(item, currentUser);

        return {
            taskStatus: item.Status || "",
            processId,
            processStatus,
            accessError: !validation.isValid && validation.error ? validation.error : undefined
        };
    }
}
