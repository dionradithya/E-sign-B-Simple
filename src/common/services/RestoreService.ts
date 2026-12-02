// Restore Request (the requestor or an eSign admin undoes a cancel, or reopens a rejection) and
// Withdraw Rejection (the approver who rejected takes it back). All bring a request back to
// Processing with a Pending task, after
// checks that keep the Power Automate flows consistent:
// - the cancel/reject is final in the flows (status written and RESTORE_WAIT_MINUTES passed),
// - the file is unchanged since (hash), and no other request is running on it,
// - for a batch document, the batch step has not been closed by the Approver flow yet.
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-users/web";
import "@pnp/sp/security";
import { PermissionKind } from "@pnp/sp/security";
import {
    LIST_PROCESS, LIST_TASKS, LIST_ACTIVITY_LOG, LIST_BATCH_NOTIFICATIONS,
    SYSTEM_CANCEL_PREFIX, FLOW_NOT_FOUND_NOTE, RESTORED_TASK_PREFIX, RESTORE_WAIT_MINUTES
} from "../constants";
import { EsignDataService } from "./EsignDataService";
import { generatePDFHash } from "../utils/HashHelper";
import { explainSpError, IBatchIssue } from "../utils/BatchErrors";
import { IPersonRef, isSamePerson } from "../utils/PersonMatch";

interface IProcessRow {
    Id: number;
    Title?: string;
    Status?: string;
    Notes?: string;
    BatchId?: string;
    HashHex?: string;
    FileRef0?: string;
    Modified?: string;
    Requestor?: IPersonRef;
}

interface ITaskRow {
    Id: number;
    Status?: string;
    StepApprover?: number | string;
    Created?: string;
    Title?: string;
}

/** Result of a check: ok, or the reason it is not possible (shown as an informative notice). */
export interface IRestoreCheck {
    ok: boolean;
    issue?: IBatchIssue;
    /** Set when ok: what the confirmation needs */
    processId?: number;
    processTitle?: string;
    taskId?: number;
    step?: number;
    inBatch?: boolean;
    /** 'restore': undo a cancel. 'reopen': undo a rejection (requestor sends it back to the approver). */
    kind?: 'restore' | 'reopen';
    /** Reopen: the approver who rejected */
    approverName?: string;
    /** Who is doing it: recorded in the task comment and the Activity Log */
    actor?: RestoreActor;
    /** Restore of a system cancel: its reason (e.g. "Document Not Found (Moved/Deleted/Renamed)") */
    systemReason?: string;
    /**
     * Batch document whose step the rest of the batch has already passed: it stays in the batch and
     * catches up (the Approver flow's catch-up branch creates its next task once this step is decided).
     */
    catchUp?: boolean;
}

/** Who restores or withdraws: the requestor, the approver who rejected, or an eSign admin. */
export type RestoreActor = 'requestor' | 'approver' | 'admin';

const fileNameOf = (ref?: string): string => (ref ? ref.split('/').pop() || ref : 'Document');
const minutesSince = (iso?: string): number => (iso ? (Date.now() - new Date(iso).getTime()) / 60000 : Number.MAX_VALUE);
const stepOf = (v: number | string | undefined): number => {
    const n = typeof v === 'number' ? v : parseInt(v || '', 10);
    return isNaN(n) ? 1 : n;
};
const fail = (name: string, cause: string, solution: string): IRestoreCheck => ({ ok: false, issue: { name, cause, solution } });

/** A manual cancel by the requestor (single Canceled Request or Cancel Batch), not a system cancel. */
export const isManualCancel = (notes?: string): boolean => {
    const n = (notes || '').trim();
    return n.indexOf(SYSTEM_CANCEL_PREFIX) !== 0 && n.toLowerCase() !== FLOW_NOT_FOUND_NOTE;
};

/**
 * A system cancel that can continue once the file is back exactly as it was: "document not found"
 * (moved, renamed, deleted, or not accessible) or "document changed" (hash mismatch). The hash check
 * in commonChecks proves the file is back. Not the flow's "initiate not found" (no task was ever
 * created) and not a batch rollback (the stamps were removed from the file).
 */
export const isResumableSystemCancel = (notes?: string): boolean => {
    const n = (notes || '').trim();
    if (n.indexOf(SYSTEM_CANCEL_PREFIX) !== 0 || n.indexOf('BatchRollback') !== -1) return false;
    const lower = n.toLowerCase();
    return lower.indexOf('not found (moved') !== -1 || lower.indexOf('mismatch') !== -1;
};

export class RestoreService {
    /** Latest Approvals Process item of a file (any status), or undefined. */
    public static async getLatestProcess(sp: SPFI, fileRef: string): Promise<IProcessRow | undefined> {
        const rows: IProcessRow[] = await sp.web.lists.getByTitle(LIST_PROCESS).items
            .select("Id", "Title", "Status", "Notes", "BatchId", "HashHex", "FileRef0", "Modified", "Requestor/Title", "Requestor/EMail", "Requestor/Name")
            .expand("Requestor")
            .filter(`FileRef0 eq '${fileRef.replace(/'/g, "''")}'`)
            .orderBy("Created", false)
            .top(1)();
        return rows[0];
    }

    /** eSign admin: site collection admin or anyone who can manage the eSign site (site owners). */
    public static async isEsignAdmin(sp: SPFI): Promise<boolean> {
        try {
            const me = await sp.web.currentUser();
            if (me.IsSiteAdmin) return true;
            return await sp.web.currentUserHasPermissions(PermissionKind.ManageWeb);
        } catch (err) {
            console.warn("[RestoreService] Admin check failed", err);
            return false;
        }
    }

    /**
     * Quick check for showing the Restore Request button: the latest request was canceled by its
     * requestor or rejected by an approver, and the user is that requestor or an eSign admin.
     */
    public static async canShowRestore(sp: SPFI, fileRef: string, userEmail: string, isAdmin: boolean = false): Promise<boolean> {
        const p = await this.getLatestProcess(sp, fileRef);
        if (!p) return false;
        const isRequestor = isSamePerson(p.Requestor, userEmail);
        if (!isRequestor && !isAdmin) return false;
        return (p.Status === 'Canceled' && (isManualCancel(p.Notes) || isResumableSystemCancel(p.Notes))) || p.Status === 'Rejected';
    }

    // ---------- shared checks ----------

    private static async hasOtherActiveRequest(sp: SPFI, fileRef: string, processId: number): Promise<boolean> {
        const rows: { Id: number }[] = await sp.web.lists.getByTitle(LIST_PROCESS).items
            .select("Id")
            .filter(`FileRef0 eq '${fileRef.replace(/'/g, "''")}' and Status eq 'Processing'`)
            .top(5)();
        return rows.some(r => r.Id !== processId);
    }

    /** True when the file in the library still matches the hash saved on the request. */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    private static async isFileUnchanged(fileRef: string, hashHex: string | undefined, context: any): Promise<boolean> {
        if (!hashHex) return true; // nothing to compare with (very old requests)
        const blob = await EsignDataService.fetchFileBlob(fileRef, context);
        return (await generatePDFHash(blob)) === hashHex;
    }

    /** True when the Approver flow already closed this batch step (or the whole batch). */
    public static async isBatchStepClosed(sp: SPFI, batchId: string, step: number): Promise<boolean> {
        const esc = (v: string): string => v.replace(/'/g, "''");
        const rows: { Id: number }[] = await sp.web.lists.getByTitle(LIST_BATCH_NOTIFICATIONS).items
            .select("Id")
            .filter(`BatchId eq '${esc(`${batchId}#S${step}`)}' or BatchId eq '${esc(`${batchId}#DONE`)}'`)
            .top(1)();
        return rows.length > 0;
    }

    /**
     * Checks shared by all actions: a failed check, or { ok: true, catchUp } when they pass
     * (catchUp: the batch has already passed this step, so the document will catch up).
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    private static async commonChecks(sp: SPFI, p: IProcessRow, step: number, what: string, context: any): Promise<IRestoreCheck> {
        const name = fileNameOf(p.FileRef0);
        const waited = minutesSince(p.Modified);
        if (waited < RESTORE_WAIT_MINUTES) {
            const left = Math.max(1, Math.ceil(RESTORE_WAIT_MINUTES - waited));
            return fail(name, `The ${what} was made less than ${RESTORE_WAIT_MINUTES} minutes ago, and the approval flow may still be processing it.`,
                `Wait about ${left} minute(s), then try again.`);
        }
        if (await this.hasOtherActiveRequest(sp, p.FileRef0 || '', p.Id)) {
            return fail(name, 'Another signature request is already running for this document.',
                'Only one request can run per document. Use that request, or cancel it first.');
        }
        let unchanged: boolean;
        try {
            unchanged = await this.isFileUnchanged(p.FileRef0 || '', p.HashHex, context);
        } catch (fileErr) {
            const why = explainSpError(fileErr, 'file');
            const missing = String((fileErr as Error)?.message || fileErr).indexOf('does not exist') !== -1 || why.cause.indexOf('not found') !== -1;
            return missing
                ? fail(name, `The file is not at its original location: ${p.FileRef0}. It may have been moved, renamed or deleted, or you do not have access to it.`,
                    'Put the file back in that folder with exactly the same name (or restore it from the Recycle Bin), make sure you can open it, then try again.')
                : fail(name, `The file could not be checked. ${why.cause}`, why.solution);
        }
        if (!unchanged) {
            return fail(name, 'The file in the library is not the same version that was being signed, so the signatures would no longer match it.',
                "If the change was not intended, open the file's Version History, restore the version saved by the last approval, then try again. Otherwise send a new request.");
        }
        const batchId = (p.BatchId || '').trim();
        if (batchId) {
            let closed: boolean;
            try {
                closed = await this.isBatchStepClosed(sp, batchId, step);
            } catch (err) {
                const why = explainSpError(err, 'request');
                return fail(name, `Could not check whether the batch has already moved on. ${why.cause}`, why.solution);
            }
            return { ok: true, catchUp: closed };
        }
        return { ok: true };
    }

    public static async logActivity(sp: SPFI, userId: number, activity: string, processTitle?: string): Promise<void> {
        try {
            await sp.web.lists.getByTitle(LIST_ACTIVITY_LOG).items.add({ Activity: activity, UserIdId: userId, ProcessTitle: processTitle || "Unknown Process" });
        } catch (err) {
            console.warn("[RestoreService] Activity Log entry failed", err);
        }
    }

    // ---------- Restore Request (requestor or eSign admin) ----------

    /** @param isAdmin the user is an eSign admin (isEsignAdmin): allowed even when not the requestor */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    public static async checkRestoreRequest(sp: SPFI, fileRef: string, userEmail: string, context: any, isAdmin: boolean = false): Promise<IRestoreCheck> {
        const name = fileNameOf(fileRef);
        try {
            const p = await this.getLatestProcess(sp, fileRef);
            if (!p || (p.Status !== 'Canceled' && p.Status !== 'Rejected')) {
                return fail(name, 'The latest request for this document is not canceled or rejected.', 'Refresh the library; only a canceled or rejected request can be restored.');
            }
            const isRequestor = isSamePerson(p.Requestor, userEmail);
            if (!isRequestor && !isAdmin) {
                return fail(name, `Only the requestor (${p.Requestor?.Title || 'unknown'}) or an eSign admin can restore this request.`, 'Ask the requestor or an eSign admin to restore it.');
            }
            // Acting as admin only when not the requestor, so the record names the right role
            const actor: RestoreActor = isRequestor ? 'requestor' : 'admin';
            if (p.Status === 'Rejected') return await this.checkReopen(sp, p, context, actor);
            const resumable = isResumableSystemCancel(p.Notes);
            if (!isManualCancel(p.Notes) && !resumable) {
                return fail(name, 'This request was canceled by the system in a way that cannot continue (it never reached an approver, or the batch was rolled back).',
                    'Open the Signature Log to see why, then send a new request.');
            }
            const systemReason = resumable ? (p.Notes || '').trim().substring(SYSTEM_CANCEL_PREFIX.length).trim() : undefined;
            const tasks: ITaskRow[] = await sp.web.lists.getByTitle(LIST_TASKS).items
                .select("Id", "Status", "StepApprover", "Created")
                .filter(`ProcessID/Id eq ${p.Id}`)
                .orderBy("Created", false)
                .top(1)();
            const last = tasks[0];
            if (!last || last.Status !== 'Canceled') {
                return fail(name, 'The request was canceled before any approver received it, so there is no task to bring back.',
                    'Send a new request for this document.');
            }
            const step = stepOf(last.StepApprover);
            const pre = await this.commonChecks(sp, p, step, 'cancel', context);
            if (!pre.ok) return pre;
            return { ok: true, catchUp: pre.catchUp, kind: 'restore', actor, systemReason, processId: p.Id, processTitle: p.Title, taskId: last.Id, step, inBatch: !!(p.BatchId || '').trim() };
        } catch (err) {
            const why = explainSpError(err, 'request');
            return fail(name, why.cause, why.solution);
        }
    }

    /** Requestor or admin reopens a rejected request: same checks as Withdraw Rejection, on the latest Rejected task. */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    private static async checkReopen(sp: SPFI, p: IProcessRow, context: any, actor: RestoreActor): Promise<IRestoreCheck> {
        const name = fileNameOf(p.FileRef0);
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const rejected: any[] = await sp.web.lists.getByTitle(LIST_TASKS).items
            .select("Id", "StepApprover", "AssignedTo/Title", "executedById/Title")
            .expand("AssignedTo", "executedById")
            .filter(`ProcessID/Id eq ${p.Id} and Status eq 'Rejected'`)
            .orderBy("Created", false)
            .top(1)();
        const task = rejected[0];
        if (!task) {
            return fail(name, 'The rejected task of this request could not be found.', 'Send a new request for this document.');
        }
        const step = stepOf(task.StepApprover);
        const pre = await this.commonChecks(sp, p, step, 'rejection', context);
        if (!pre.ok) return pre;
        const assigned = Array.isArray(task.AssignedTo) ? task.AssignedTo[0] : task.AssignedTo;
        const approverName = (task.executedById && task.executedById.Title) || (assigned && assigned.Title) || 'the approver';
        return { ok: true, catchUp: pre.catchUp, kind: 'reopen', actor, processId: p.Id, processTitle: p.Title, taskId: task.Id, step, inBatch: !!(p.BatchId || '').trim(), approverName };
    }

    /** Brings the canceled request back: Process to Processing, its last task back to Pending. */
    public static async restoreRequest(sp: SPFI, check: IRestoreCheck, userName: string, userId: number): Promise<void> {
        // Process first, so the Approver flow sees an active request when the task turns Pending
        await sp.web.lists.getByTitle(LIST_PROCESS).items.getById(check.processId as number).update({ Status: 'Processing', Notes: '' });
        await sp.web.lists.getByTitle(LIST_TASKS).items.getById(check.taskId as number).update({
            Status: 'Pending',
            Comments: `${RESTORED_TASK_PREFIX} request restored by ${check.actor === 'admin' ? 'admin ' : ''}${userName}`
        });
        await this.logActivity(sp, userId, check.actor === 'admin' ? 'Restored Signature Request (by admin)' : 'Restored Signature Request', check.processTitle);
    }

    // ---------- Withdraw Rejection (approver who rejected) ----------

    /**
     * @param taskId the Rejected task from My Approval History
     * @param decidedByMe the current user took the reject decision (not a delegate acting for them)
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    public static async checkWithdrawRejection(sp: SPFI, taskId: number, decidedByMe: boolean, context: any): Promise<IRestoreCheck> {
        try {
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            const task: any = await sp.web.lists.getByTitle(LIST_TASKS).items.getById(taskId)
                .select("Id", "Status", "StepApprover", "ProcessID/Id").expand("ProcessID")();
            const processId: number | undefined = task.ProcessID && task.ProcessID.Id;
            const p: IProcessRow | undefined = processId
                ? await sp.web.lists.getByTitle(LIST_PROCESS).items.getById(processId)
                    .select("Id", "Title", "Status", "Notes", "BatchId", "HashHex", "FileRef0", "Modified")()
                : undefined;
            const name = fileNameOf(p && p.FileRef0);
            if (!p) return fail(name, 'The request of this decision no longer exists.', 'Nothing to withdraw.');
            if (!decidedByMe) {
                return fail(name, 'Only the person who rejected the document can withdraw the rejection. This one was decided by your delegate.',
                    'Ask the person who rejected it to withdraw it.');
            }
            if (task.Status !== 'Rejected') return fail(name, 'This decision is not a rejection anymore.', 'Refresh the page.');
            if (p.Status === 'Processing') {
                return fail(name, 'The rejection is still being processed by the approval flow.', 'Wait about a minute, then refresh and try again.');
            }
            if (p.Status !== 'Rejected') {
                return fail(name, `The request is now ${p.Status}, so the rejection can no longer be withdrawn.`,
                    'Ask the requestor to send a new request if the document still needs signing.');
            }
            const step = stepOf(task.StepApprover);
            const pre = await this.commonChecks(sp, p, step, 'rejection', context);
            if (!pre.ok) return pre;
            return { ok: true, catchUp: pre.catchUp, kind: 'reopen', actor: 'approver', processId: p.Id, processTitle: p.Title, taskId, step, inBatch: !!(p.BatchId || '').trim() };
        } catch (err) {
            const why = explainSpError(err, 'request');
            return fail('Document', why.cause, why.solution);
        }
    }

    /**
     * Takes the rejection back: Process to Processing, and a new Pending task for the same step and
     * approvers. The Rejected task stays as the record of the original decision.
     */
    public static async withdrawRejection(sp: SPFI, check: IRestoreCheck, userName: string, userId: number): Promise<void> {
        const tasks = sp.web.lists.getByTitle(LIST_TASKS).items;
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const old: any = await tasks.getById(check.taskId as number)();

        const processItem = sp.web.lists.getByTitle(LIST_PROCESS).items.getById(check.processId as number);
        try {
            await processItem.update({ Status: 'Processing', Notes: '', Rejectedby: '' });
        } catch {
            await processItem.update({ Status: 'Processing', Notes: '' }); // Rejectedby column missing
        }

        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const copy: any = {
            Title: old.Title,
            ProcessIDId: check.processId,
            Status: 'Pending',
            StepApprover: old.StepApprover,
            TotalApprover: old.TotalApprover,
            // The Approver flow emails the requestor for "rejection withdrawn" (the approver's own
            // withdrawal), and the approver for "rejection reopened" (by the requestor or an admin)
            Comments: check.actor === 'approver'
                ? `${RESTORED_TASK_PREFIX} rejection withdrawn by ${userName}`
                : `${RESTORED_TASK_PREFIX} rejection reopened by ${check.actor === 'admin' ? 'admin' : 'requestor'} ${userName}`
        };
        // Same approvers (and secretaries) as the rejected task; single or multi person columns
        ['AssignedToId', 'SecretaryId', 'Requestor', 'DocumentID'].forEach(k => {
            if (old[k] !== undefined && old[k] !== null) copy[k] = old[k];
        });
        await tasks.add(copy);

        const activity = check.actor === 'approver' ? 'Rejection Withdrawn'
            : check.actor === 'admin' ? 'Rejection Reopened by Admin' : 'Rejection Reopened by Requestor';
        await this.logActivity(sp, userId, activity, check.processTitle);
    }
}
