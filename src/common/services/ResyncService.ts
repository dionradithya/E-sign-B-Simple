// Resync Request: pushes a stuck request again. A request is stuck when it is still Processing but has
// no Pending task (e.g. the Approver flow stopped before creating the next approver's task). Resync
// touches the last Approved task, which makes the Approver flow run again for it; the flow is safe to
// re-run (it skips work that already exists) and, for a batch whose step is closed, takes its catch-up
// path. The Reminder flow does the same automatically every hour.
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { LIST_TASKS } from "../constants";
import { RestoreService } from "./RestoreService";
import { explainSpError, IBatchIssue } from "../utils/BatchErrors";
import { withDecisionTime } from "../utils/DecisionTime";
import { isSamePerson } from "../utils/PersonMatch";

/** Minutes the last approval must be old before a resync, so a flow run still working on it is not doubled. */
export const RESYNC_WAIT_MINUTES = 10;

interface ITaskRow {
    Id: number;
    Status?: string;
    StepApprover?: number | string;
    TotalApprover?: number | string;
    Modified?: string;
    ReminderSent?: number;
    AssignedTo?: { Title?: string } | { Title?: string }[];
    executedById?: { Title?: string };
}

export interface IResyncCheck {
    ok: boolean;
    issue?: IBatchIssue;
    processTitle?: string;
    taskId?: number;
    step?: number;
    totalSteps?: number;
    approverName?: string;
    inBatch?: boolean;
    /** Set when the check was not ok because the request is simply waiting, not stuck */
    waitingFor?: string;
}

const num = (v: number | string | undefined, fallback: number): number => {
    const n = typeof v === 'number' ? v : parseInt(v || '', 10);
    return isNaN(n) ? fallback : n;
};
const nameOf = (t: ITaskRow): string => {
    const a = Array.isArray(t.AssignedTo) ? t.AssignedTo[0] : t.AssignedTo;
    return (t.executedById && t.executedById.Title) || (a && a.Title) || 'the approver';
};

export class ResyncService {
    private static async load(sp: SPFI, fileRef: string): Promise<{ p?: Awaited<ReturnType<typeof RestoreService.getLatestProcess>>; tasks: ITaskRow[] }> {
        const p = await RestoreService.getLatestProcess(sp, fileRef);
        if (!p || p.Status !== 'Processing') return { p, tasks: [] };
        const tasks: ITaskRow[] = await sp.web.lists.getByTitle(LIST_TASKS).items
            .select("Id", "Status", "StepApprover", "TotalApprover", "Modified", "ReminderSent", "AssignedTo/Title", "executedById/Title")
            .expand("AssignedTo", "executedById")
            .filter(`ProcessID/Id eq ${p.Id}`)
            .orderBy("Created", false)
            .top(500)();
        return { p, tasks };
    }

    /** Quick check for showing the button: Processing, no Pending task, and the user is the requestor or an admin. */
    public static async canShowResync(sp: SPFI, fileRef: string, userEmail: string, isAdmin: boolean): Promise<boolean> {
        const { p, tasks } = await this.load(sp, fileRef);
        if (!p || p.Status !== 'Processing') return false;
        const isRequestor = isSamePerson(p.Requestor, userEmail);
        return (isRequestor || isAdmin) && !tasks.some(t => t.Status === 'Pending');
    }

    public static async checkResync(sp: SPFI, fileRef: string, userEmail: string, isAdmin: boolean): Promise<IResyncCheck> {
        const name = fileRef.split('/').pop() || 'Document';
        const fail = (cause: string, solution: string, waitingFor?: string): IResyncCheck => ({ ok: false, issue: { name, cause, solution }, waitingFor });
        try {
            const { p, tasks } = await this.load(sp, fileRef);
            if (!p || p.Status !== 'Processing') return fail('This request is not active anymore.', 'Refresh the library to see its current status.');
            const isRequestor = isSamePerson(p.Requestor, userEmail);
            if (!isRequestor && !isAdmin) return fail('Only the requestor or an eSign admin can resync this request.', 'Ask the requestor or an eSign admin.');

            const pending = tasks.filter(t => t.Status === 'Pending');
            if (pending.length > 0) {
                const who = pending.map(nameOf).join(', ');
                return fail(`The request is not stuck: it is waiting for ${who}.`, 'No resync is needed. The approver can find it in My Pending Tasks.', who);
            }
            if (tasks.length === 0) {
                return fail('The request never received its first task: the start-up flow (Initiate) did not finish for it.',
                    'Ask an eSign admin to check the Initiate flow run, or cancel the request and send it again.');
            }
            const approved = tasks.filter(t => t.Status === 'Approved')
                .sort((a, b) => num(b.StepApprover, 1) - num(a.StepApprover, 1))[0];
            if (!approved) {
                return fail('The request has no approved step to continue from.', 'Cancel the request and send it again, or ask an eSign admin.');
            }
            const step = num(approved.StepApprover, 1);
            const minutes = approved.Modified ? (Date.now() - new Date(approved.Modified).getTime()) / 60000 : Number.MAX_VALUE;
            if (minutes < RESYNC_WAIT_MINUTES) {
                return fail(`Step ${step} was approved less than ${RESYNC_WAIT_MINUTES} minutes ago, and the approval flow may still be creating the next task.`,
                    `Wait about ${Math.max(1, Math.ceil(RESYNC_WAIT_MINUTES - minutes))} minute(s), then refresh and try again.`);
            }
            const batchId = (p.BatchId || '').trim();
            if (batchId && !(await RestoreService.isBatchStepClosed(sp, batchId, step))) {
                return fail(`The request is not stuck: its batch is waiting for the other documents at step ${step} to be decided.`,
                    'It continues by itself as soon as they are. No resync is needed.', `other documents of the batch at step ${step}`);
            }
            return {
                ok: true, processTitle: p.Title, taskId: approved.Id, step, totalSteps: num(approved.TotalApprover, step),
                approverName: nameOf(approved), inBatch: !!batchId
            };
        } catch (err) {
            const why = explainSpError(err, 'request');
            return fail(why.cause, why.solution);
        }
    }

    /**
     * When the task first became Approved/Rejected, from its version history (oldest version with that
     * status). Recovers the real decision time even after the task was touched before. Undefined when
     * versions cannot be read (e.g. versioning off).
     */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    private static async firstDecisionTime(item: any): Promise<string | undefined> {
        try {
            const versions: { Status?: string; Modified?: string }[] = await item.versions.select("Status", "Modified")();
            const decided = versions
                .filter(v => v.Status === 'Approved' || v.Status === 'Rejected')
                .map(v => v.Modified || '')
                .filter(m => !!m)
                .sort();
            return decided[0];
        } catch (err) {
            console.warn("[ResyncService] Could not read the task's version history", err);
            return undefined;
        }
    }

    /**
     * Touches the last Approved task so the Approver flow runs for it again. Its decision time is kept
     * in ResponseData first, because touching the task changes its Modified date.
     */
    public static async resync(sp: SPFI, check: IResyncCheck, userId: number): Promise<void> {
        await this.touchApprovedTask(sp, check.taskId as number);
        await RestoreService.logActivity(sp, userId, `Resync Requested (step ${check.step})`, check.processTitle);
    }

    /**
     * Makes the Approver flow run again for an Approved task (ReminderSent + 1), keeping its decision time in
     * ResponseData. `extra` fields are written in the same update (e.g. a new TotalApprover).
     */
    public static async touchApprovedTask(sp: SPFI, taskId: number, extra: Record<string, unknown> = {}): Promise<void> {
        const item = sp.web.lists.getByTitle(LIST_TASKS).items.getById(taskId);
        const current: { ReminderSent?: number; ResponseData?: string; Modified?: string } = await item.select("ReminderSent", "ResponseData", "Modified")();
        const decidedAt = (await this.firstDecisionTime(item)) || current.Modified || new Date().toISOString();
        await item.update({
            ...extra,
            ReminderSent: (current.ReminderSent || 0) + 1,
            ResponseData: withDecisionTime(current.ResponseData, decidedAt)
        });
    }
}
