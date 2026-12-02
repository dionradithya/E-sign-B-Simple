// Manage Approvers: the requestor or an eSign admin changes or removes an approver who has not decided yet,
// while the request is running. The approval route lives in ProcessData.ProcessSignature (step N =
// ProcessSignature[N - 1]); the Approver flow creates the next task from it when a step is approved, and
// completes the request when the approved step is the last one (StepApprover = TotalApprover).
// To stay consistent with the flows:
// - a Pending task is re-assigned in place (its status does not change), so the flow keeps waiting on it;
// - removing the last approver while they are Pending cancels that task and touches the last Approved task
//   (as Resync does) with the new total, so the flow re-checks it and completes the request;
// - removing is not offered for batch documents, whose documents move step by step together.
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/fields";
import "@pnp/sp/site-users/web";
import { LIST_PROCESS, LIST_TASKS } from "../constants";
import { RestoreService } from "./RestoreService";
import { ResyncService } from "./ResyncService";
import { IApprovalMapItem } from "./ApprovalService";
import { WhitelistService } from "./WhitelistService";
import { explainSpError, IBatchIssue } from "../utils/BatchErrors";
import { sanitizeApproverName } from "../utils/helper";
import { isSamePerson } from "../utils/PersonMatch";

/** One approver of ProcessData.ProcessSignature (other properties are kept as they are). */
export interface IRouteSigner {
    userId?: number;
    displayNameApprover?: string;
    emailApprover?: string;
    badgeNumberApprover?: string;
    authorizedApprovers?: string;
    secretaries?: string;
    Placeholder?: { displayName?: string; BadgeNumber?: string; [key: string]: unknown }[];
    [key: string]: unknown;
}

export type RouteStepStatus = 'Approved' | 'Pending' | 'Waiting';

export interface IRouteStep {
    step: number;
    name: string;
    email: string;
    status: RouteStepStatus;
    /** Task of the step: the Pending one, or the Approved one */
    taskId?: number;
    decidedOn?: string;
}

interface ITaskRow {
    Id: number;
    Status?: string;
    StepApprover?: number | string;
    Modified?: string;
    AssignedTo?: { Title?: string } | { Title?: string }[];
}

/** The request as loaded for Manage Approvers, or why it cannot be managed now. */
export interface IApproverRoute {
    ok: boolean;
    issue?: IBatchIssue;
    processId?: number;
    processTitle?: string;
    fileRef?: string;
    inBatch?: boolean;
    steps?: IRouteStep[];
    /** Raw ProcessData (parsed) and ProcessSignature, rewritten on a change */
    processData?: { ProcessSignature: IRouteSigner[]; [key: string]: unknown };
}

const num = (v: number | string | undefined): number => {
    const n = typeof v === 'number' ? v : parseInt(v || '', 10);
    return isNaN(n) ? 0 : n;
};
const fileNameOf = (ref?: string): string => (ref ? ref.split('/').pop() || ref : 'Document');
const fail = (name: string, cause: string, solution: string): IApproverRoute => ({ ok: false, issue: { name, cause, solution } });
const splitEmails = (value?: string): string[] => (value || '').split(/[;,]/).map(e => e.trim()).filter(Boolean);

export class ApproverChangeService {
    /** Quick check for showing the button: an active request, and the user is its requestor or an admin. */
    public static async canShow(sp: SPFI, fileRef: string, userEmail: string, isAdmin: boolean): Promise<boolean> {
        const p = await RestoreService.getLatestProcess(sp, fileRef);
        if (!p || p.Status !== 'Processing') return false;
        return isAdmin || (isSamePerson(p.Requestor, userEmail));
    }

    /** Loads the approval route with the status of each step. */
    public static async load(sp: SPFI, fileRef: string, userEmail: string, isAdmin: boolean): Promise<IApproverRoute> {
        const name = fileNameOf(fileRef);
        try {
            const p = await RestoreService.getLatestProcess(sp, fileRef);
            if (!p || p.Status !== 'Processing') return fail(name, 'This document has no active signature request.', 'Refresh the library to see its current status.');
            const isRequestor = isSamePerson(p.Requestor, userEmail);
            if (!isRequestor && !isAdmin) {
                return fail(name, `Only the requestor (${p.Requestor?.Title || 'unknown'}) or an eSign admin can change the approvers.`, 'Ask the requestor or an eSign admin.');
            }

            const item: { ProcessData?: string } = await sp.web.lists.getByTitle(LIST_PROCESS).items.getById(p.Id).select("ProcessData")();
            let processData: IApproverRoute['processData'];
            try {
                processData = JSON.parse(item.ProcessData || '');
            } catch {
                processData = undefined;
            }
            const signers = processData && Array.isArray(processData.ProcessSignature) ? processData.ProcessSignature : [];
            if (!processData || signers.length === 0) {
                return fail(name, 'The approval route of this request could not be read.', 'Ask an eSign admin to check the request.');
            }

            const tasks: ITaskRow[] = await sp.web.lists.getByTitle(LIST_TASKS).items
                .select("Id", "Status", "StepApprover", "Modified", "AssignedTo/Title")
                .expand("AssignedTo")
                .filter(`ProcessID/Id eq ${p.Id}`)
                .orderBy("Created", true)
                .top(500)();

            const pending = tasks.filter(t => t.Status === 'Pending');
            if (pending.length === 0) {
                return fail(name, 'Nobody has a task on this request right now, so the approval flow may still be creating the next one.',
                    'Wait a few minutes and try again. If it stays like this, use Resync Request first.');
            }
            if (pending.length > 1) {
                return fail(name, 'This request has more than one Pending task.', 'Ask an eSign admin to check the request before changing approvers.');
            }

            const steps: IRouteStep[] = signers.map((s, i) => {
                const step = i + 1;
                const stepTasks = tasks.filter(t => num(t.StepApprover) === step);
                const pendingTask = stepTasks.filter(t => t.Status === 'Pending')[0];
                const approvedTask = stepTasks.filter(t => t.Status === 'Approved').pop();
                return {
                    step,
                    name: s.displayNameApprover || s.emailApprover || `Approver ${step}`,
                    email: s.emailApprover || '',
                    status: pendingTask ? 'Pending' : approvedTask ? 'Approved' : 'Waiting',
                    taskId: pendingTask ? pendingTask.Id : approvedTask ? approvedTask.Id : undefined,
                    decidedOn: approvedTask && !pendingTask ? approvedTask.Modified : undefined
                };
            });

            return { ok: true, processId: p.Id, processTitle: p.Title, fileRef, inBatch: !!(p.BatchId || '').trim(), steps, processData };
        } catch (err) {
            const why = explainSpError(err, 'request');
            return fail(name, why.cause, why.solution);
        }
    }

    /** Why `step` cannot be removed, or undefined when it can. */
    public static removeBlocker(route: IApproverRoute, step: number): string | undefined {
        const steps = route.steps || [];
        const target = steps[step - 1];
        if (!target || target.status === 'Approved') return 'This approver has already approved.';
        if (route.inBatch) return 'Approvers cannot be removed from a batch document: all documents of a batch move step by step together. Change the approver instead, or cancel this document.';
        if (steps.length <= 1) return 'This is the only approver. Cancel the request instead.';
        const isLast = step === steps.length;
        if (target.status === 'Pending' && isLast && !(steps[step - 2] && steps[step - 2].status === 'Approved')) {
            return 'The request has no approved step to complete from. Cancel the request instead.';
        }
        return undefined;
    }

    /**
     * Replaces the approver of a step that has not decided yet with an Approval Map person. A Pending task is
     * re-assigned in place (approver, delegate and secretary); their signature boxes stay where they were.
     */
    public static async changeApprover(sp: SPFI, route: IApproverRoute, step: number, person: IApprovalMapItem, actorName: string, actorId: number): Promise<void> {
        const signers = (route.processData as NonNullable<IApproverRoute['processData']>).ProcessSignature;
        const target = (route.steps || [])[step - 1];
        if (!target || target.status === 'Approved') throw new Error('This approver has already approved and cannot be changed.');
        const email = (person.Approver.EMail || '').toLowerCase();
        if (signers.some(s => (s.emailApprover || '').toLowerCase() === email)) {
            throw new Error(`${person.Approver.Title} is already an approver of this request.`);
        }

        let badgeNumber = '';
        try {
            const whitelist = await WhitelistService.getWhitelistItem(sp, person.Approver.EMail);
            badgeNumber = (whitelist && whitelist.BadgeNumber) || '';
        } catch (err) {
            console.warn('[ApproverChangeService] Badge lookup failed; continuing without badge', err);
        }

        const old = signers[step - 1];
        const replacement: IRouteSigner = {
            ...old,
            userId: person.Approver.Id,
            displayNameApprover: person.Approver.Title,
            emailApprover: person.Approver.EMail,
            badgeNumberApprover: badgeNumber,
            authorizedApprovers: person.AuthorizedApprovers || '',
            secretaries: person.Secretaries || '',
            // The approval form finds the boxes by approver name, so they carry the new name
            Placeholder: (old.Placeholder || []).map(p => ({ ...p, displayName: sanitizeApproverName(person.Approver.Title), BadgeNumber: badgeNumber }))
        };
        const nextSigners = signers.map((s, i) => (i === step - 1 ? replacement : s));

        if (target.status === 'Pending' && target.taskId) {
            await this.assertStillPending(sp, target.taskId);
            await this.saveRoute(sp, route, nextSigners);
            await this.reassignTask(sp, target.taskId, replacement, `Approver changed from ${target.name} to ${person.Approver.Title} by ${actorName}`);
        } else {
            await this.saveRoute(sp, route, nextSigners);
        }
        await RestoreService.logActivity(sp, actorId, `Approver Changed (step ${step}: ${target.name} to ${person.Approver.Title})`, route.processTitle);
    }

    /** Removes the approver of a step that has not decided yet (see removeBlocker for when it is allowed). */
    public static async removeApprover(sp: SPFI, route: IApproverRoute, step: number, actorName: string, actorId: number): Promise<void> {
        const blocker = this.removeBlocker(route, step);
        if (blocker) throw new Error(blocker);
        const steps = route.steps as IRouteStep[];
        const signers = (route.processData as NonNullable<IApproverRoute['processData']>).ProcessSignature;
        const target = steps[step - 1];
        const nextSigners = signers.filter((_, i) => i !== step - 1);
        const total = nextSigners.length;
        const pending = steps.filter(s => s.status === 'Pending')[0];

        if (target.status === 'Waiting') {
            // Later step: the Pending task finishes with the new total, so the flow skips the removed approver
            await this.saveRoute(sp, route, nextSigners);
            if (pending && pending.taskId) await sp.web.lists.getByTitle(LIST_TASKS).items.getById(pending.taskId).update({ TotalApprover: total });
        } else if (step < steps.length) {
            // Current step, others follow: the Pending task goes to the next approver (who moves up to this step)
            await this.assertStillPending(sp, target.taskId as number);
            await this.saveRoute(sp, route, nextSigners);
            const next = nextSigners[step - 1];
            await this.reassignTask(sp, target.taskId as number, next,
                `Approver ${target.name} removed by ${actorName}; continues with ${next.displayNameApprover || 'the next approver'}`, { TotalApprover: total });
        } else {
            // Current and last step: cancel it, and let the flow re-check the last approved step as the final one
            await this.assertStillPending(sp, target.taskId as number);
            await this.saveRoute(sp, route, nextSigners);
            await sp.web.lists.getByTitle(LIST_TASKS).items.getById(target.taskId as number).update({
                Status: 'Canceled',
                Comments: `Approver removed by ${actorName}`
            });
            const lastApproved = steps[step - 2];
            await ResyncService.touchApprovedTask(sp, lastApproved.taskId as number, { TotalApprover: total });
        }
        await RestoreService.logActivity(sp, actorId, `Approver Removed (step ${step}: ${target.name})`, route.processTitle);
    }

    // ---------- helpers ----------

    /** Stops when the approver decided while the dialog was open. */
    private static async assertStillPending(sp: SPFI, taskId: number): Promise<void> {
        const task: { Status?: string } = await sp.web.lists.getByTitle(LIST_TASKS).items.getById(taskId).select("Status")();
        if (task.Status !== 'Pending') {
            throw new Error(`The approver has just ${(task.Status || 'changed').toLowerCase()} this step, so nothing was changed. Close this window and open it again.`);
        }
    }

    /** Writes the new route into ProcessData and the notification list (UserNotif). */
    private static async saveRoute(sp: SPFI, route: IApproverRoute, signers: IRouteSigner[]): Promise<void> {
        const processData = { ...(route.processData as NonNullable<IApproverRoute['processData']>), ProcessSignature: signers };
        await sp.web.lists.getByTitle(LIST_PROCESS).items.getById(route.processId as number).update({
            ProcessData: JSON.stringify(processData),
            UserNotif: signers.map(s => s.emailApprover || '').filter(Boolean).join(';')
        });
    }

    /**
     * Gives a Pending task to another approver: AssignedTo = approver then delegate (as the flow creates it),
     * Secretary = their secretary. Single or multi person columns are written in their own shape.
     */
    private static async reassignTask(sp: SPFI, taskId: number, signer: IRouteSigner, comment: string, extra: Record<string, unknown> = {}): Promise<void> {
        const [assignedMulti, secretaryMulti] = await Promise.all([this.isMultiPerson(sp, 'AssignedTo'), this.isMultiPerson(sp, 'Secretary')]);
        const delegateIds = await this.userIds(sp, splitEmails(signer.authorizedApprovers));
        const secretaryIds = await this.userIds(sp, splitEmails(signer.secretaries));
        const assignedIds = [signer.userId as number].concat(delegateIds.filter(id => id !== signer.userId));

        const update: Record<string, unknown> = {
            ...extra,
            AssignedToId: assignedMulti ? assignedIds : assignedIds[0],
            Comments: comment
        };
        if (secretaryMulti !== undefined) update.SecretaryId = secretaryMulti ? secretaryIds : (secretaryIds[0] || null);
        await sp.web.lists.getByTitle(LIST_TASKS).items.getById(taskId).update(update);
    }

    /** True for a multi person column, false for single, undefined when the column does not exist. */
    private static async isMultiPerson(sp: SPFI, internalName: string): Promise<boolean | undefined> {
        try {
            const field: { AllowMultipleValues?: boolean } = await sp.web.lists.getByTitle(LIST_TASKS).fields
                .getByInternalNameOrTitle(internalName).select("AllowMultipleValues")();
            return !!field.AllowMultipleValues;
        } catch {
            return undefined;
        }
    }

    /** eSign site user IDs of the given emails (users are added to the site when needed); unknown emails are skipped. */
    private static async userIds(sp: SPFI, emails: string[]): Promise<number[]> {
        const ids: number[] = [];
        for (const email of emails) {
            try {
                const res = await sp.web.ensureUser(email);
                const user = res as unknown as { data?: { Id: number }; Id?: number };
                const id = user.data ? user.data.Id : user.Id;
                if (id && ids.indexOf(id) === -1) ids.push(id);
            } catch (err) {
                console.warn(`[ApproverChangeService] Could not resolve ${email}`, err);
            }
        }
        return ids;
    }
}
