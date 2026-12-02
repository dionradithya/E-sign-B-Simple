// When an approver decided a task. Approve/Reject store it as "decidedOn" in the task's ResponseData
// (JSON). Older tasks do not have it, so their Modified date is used; Modified alone is not reliable,
// because Resync and the Reminder flow's auto-heal touch approved tasks to restart the approval flow.

interface IDecisionRow {
    Status?: string;
    Modified?: string;
    ResponseData?: string;
}

/** decidedOn from ResponseData, or undefined. */
export function storedDecisionTime(responseData?: string): string | undefined {
    if (!responseData) return undefined;
    try {
        const parsed = JSON.parse(responseData);
        return parsed && typeof parsed.decidedOn === 'string' ? parsed.decidedOn : undefined;
    } catch {
        return undefined;
    }
}

/** Decision time of an Approved/Rejected task (undefined for undecided tasks). */
export function decisionTime(t: IDecisionRow): string | undefined {
    if (t.Status !== 'Approved' && t.Status !== 'Rejected') return undefined;
    return storedDecisionTime(t.ResponseData) || t.Modified;
}

/** ResponseData with decidedOn set to `when` if it has none yet (keeps the other client info). */
export function withDecisionTime(responseData: string | undefined, when: string): string {
    let parsed: Record<string, unknown> = {};
    try {
        const p = responseData ? JSON.parse(responseData) : {};
        if (p && typeof p === 'object') parsed = p;
    } catch { /* not JSON: start fresh */ }
    if (typeof parsed.decidedOn !== 'string') parsed.decidedOn = when;
    return JSON.stringify(parsed);
}
