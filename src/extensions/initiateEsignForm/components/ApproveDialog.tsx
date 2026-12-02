import * as React from 'react';
import { Dialog, DialogType, DialogFooter, TextField, PrimaryButton, DefaultButton, Spinner, SpinnerSize } from '@fluentui/react';
import { REMARKS_MAX_LENGTH } from '../../../common/constants';

export interface IApproveDialogProps {
    hidden: boolean;
    isSaving: boolean;
    comment: string;
    onCommentChange: (value: string) => void;
    /** Shows the Remarks field (the request has an approval box with a remarks row) */
    showRemarks: boolean;
    /** Approval-box cell of the approver, e.g. "Treasury" */
    remarksLabel?: string;
    remarks: string;
    remarksError?: string;
    onRemarksChange: (value: string) => void;
    onConfirm: () => void;
    onDismiss: () => void;
}

/** Approve confirmation: optional internal comment and, when the request has one, the optional printed remark. */
export const ApproveDialog: React.FC<IApproveDialogProps> = (props) => (
    <Dialog
        hidden={props.hidden}
        onDismiss={props.onDismiss}
        dialogContentProps={{
            type: DialogType.normal,
            title: 'Approve Document',
            subText: 'Are you sure you want to APPROVE this document? This action cannot be undone.'
        }}
        modalProps={{
            isBlocking: true,
            styles: { main: { maxWidth: 500 } }
        }}
    >
        <TextField
            label="Comments (Optional)"
            multiline
            rows={3}
            value={props.comment}
            onChange={(e, val) => props.onCommentChange(val || '')}
            placeholder="Add optional comments..."
            description={props.showRemarks ? "Internal note, shown in the Approval Log only." : undefined}
        />
        {props.showRemarks && (
            <TextField
                label="Remarks (Optional)"
                multiline
                autoAdjustHeight
                rows={2}
                maxLength={REMARKS_MAX_LENGTH}
                value={props.remarks}
                onChange={(e, val) => props.onRemarksChange(val || '')}
                placeholder="Add a remark to print on the document..."
                description={`Printed in the Remarks section of the approval box${props.remarksLabel ? ` as "${props.remarksLabel} (your first name): ..."` : ''}. ${props.remarks.length}/${REMARKS_MAX_LENGTH}`}
                errorMessage={props.remarksError}
                styles={{ root: { marginTop: 12 } }}
            />
        )}
        <DialogFooter>
            <PrimaryButton onClick={props.onConfirm} disabled={props.isSaving}>
                {props.isSaving ? <Spinner size={SpinnerSize.xSmall} styles={{ root: { marginRight: 8 } }} /> : null}
                {props.isSaving ? "Approving..." : "Approve"}
            </PrimaryButton>
            <DefaultButton onClick={props.onDismiss} text="Cancel" />
        </DialogFooter>
    </Dialog>
);
