// Plain-language explanation of a system cancel: what happened, what to check, and what to do next.
// Pure: no SharePoint, PnPjs or React dependencies.
import { SYSTEM_CANCEL_PREFIX, FLOW_NOT_FOUND_NOTE } from '../constants';

export interface ICancelExplanation {
    /** Short name of the cause, e.g. "The document was changed" */
    title: string;
    /** What happened, in one or two sentences */
    whatHappened: string;
    /** What the requestor can check to find out why */
    checks: string[];
    /** What the requestor should do to get the document signed */
    nextSteps: string[];
    /** One line for approvers: they have nothing to do */
    forApprover: string;
}

const APPROVER_NO_ACTION = 'No action is needed from you. If the document still needs your signature, the requestor will send a new request.';

/**
 * Explains a canceled request from its Process Notes. Returns undefined for a requestor cancel
 * (Notes empty or not starting with the system prefix), so callers show only the plain reason then.
 */
export function explainCancel(notes: string | undefined): ICancelExplanation | undefined {
    const raw = (notes || '').trim();
    const lower = raw.toLowerCase();
    const isSystem = raw.indexOf(SYSTEM_CANCEL_PREFIX) === 0 || lower === FLOW_NOT_FOUND_NOTE;
    if (!isSystem) return undefined;

    if (lower.indexOf('mismatch') !== -1) {
        return {
            title: 'The document was changed after the request was sent',
            whatHappened: 'The PDF in the library no longer matches the version that was sent for signature, so the system stopped the request to protect the signatures. This happens when the file is edited, replaced, or saved again outside eSign.',
            checks: [
                'Open the file\'s Version History in the library: see who saved a new version, and when.',
                'Was the PDF opened and saved in another app (Acrobat, Edge, Word) or annotated there?',
                'Was a file with the same name uploaded again, replacing it?',
                'Is the folder synced with OneDrive on someone\'s computer? A sync can upload a changed copy without anyone noticing.'
            ],
            nextSteps: [
                'If the change was not intended: in Version History, restore the version saved by the last approval. Then select the file and click Restore Request (requestor or eSign admin): the request continues where it stopped and earlier approvals are kept.',
                'If the new version is the one to sign: send a new request for it.',
                'Do not edit the PDF outside eSign while it is being signed.'
            ],
            forApprover: APPROVER_NO_ACTION
        };
    }

    if (lower.indexOf('not found') !== -1) {
        return {
            title: 'The document could not be found',
            whatHappened: lower === FLOW_NOT_FOUND_NOTE || lower.indexOf('started') !== -1
                ? 'When the request was started, the PDF was no longer at its location in the library, so no approver could be assigned.'
                : 'The PDF could not be opened at the location it had when the request was sent. Older eSign versions also stopped requests this way when an approver simply had no access to the file.',
            checks: [
                'Is the file still in the same folder with the same name? A new name or folder counts as a new location.',
                'Was it deleted? Look in the site\'s Recycle Bin.',
                'Does the approver of the canceled step have access to the file (Manage access) and to the eSign site?'
            ],
            nextSteps: lower === FLOW_NOT_FOUND_NOTE || lower.indexOf('started') !== -1
                ? ['Put the file back where it was, or restore it from the Recycle Bin.', 'Send a new request for the file.']
                : [
                    'Put the file back in the same folder with the same name (or restore it from the Recycle Bin), and give the approver access if needed.',
                    'Select the file and click Restore Request (requestor or eSign admin): the request continues where it stopped and earlier approvals are kept.',
                    'If the file must stay at its new location: send a new request there.'
                ],
            forApprover: APPROVER_NO_ACTION
        };
    }

    if (raw.indexOf('BatchRollback') !== -1) {
        return {
            title: 'The batch could not be sent completely',
            whatHappened: 'While the batch was being sent, one document failed, so every document of the batch was stopped and nothing was left half-sent.',
            checks: [
                'The message shown on the Request Signature page named the document that failed and why.',
                'Is that file checked out, open for editing by someone, or blocked by permissions?'
            ],
            nextSteps: [
                'Fix the cause of the failed document.',
                'Select the files again in the library and click Request Signature (Batch).'
            ],
            forApprover: APPROVER_NO_ACTION
        };
    }

    return {
        title: 'The request was stopped by the system',
        whatHappened: 'The system stopped this request automatically.',
        checks: [
            'Check that the file is still in the library, unchanged, and that you still have access to it.'
        ],
        nextSteps: [
            'Send a new request. If it is stopped again, give the request code to the administrator.'
        ],
        forApprover: APPROVER_NO_ACTION
    };
}
