import * as React from 'react';
import { Dialog, DialogType, DialogFooter, TextField, PrimaryButton, DefaultButton, Spinner, SpinnerSize, Text } from '@fluentui/react';
import { ConfirmDialog, dangerButtonStyles } from '../../../common/components/ConfirmDialog';

export interface IRejectDialogProps {
    /** Step 1 (reason) is open */
    open: boolean;
    /** Step 2 ("Reject this document?") is open */
    confirmOpen: boolean;
    isSaving: boolean;
    fileName: string;
    /** The document is one tab of a batch: only it is rejected */
    isBatch: boolean;
    reason: string;
    reasonError?: string;
    onReasonChange: (value: string) => void;
    /** Step 1 Reject button: validates the reason and opens step 2 */
    onRequestConfirm: () => void;
    /** Step 2 confirmed: writes the reject */
    onConfirm: () => void;
    /** Step 2 Back: returns to the reason */
    onBack: () => void;
    onDismiss: () => void;
}

/** Two-step reject: enter a reason, then confirm with the reason and its consequences shown. */
export const RejectDialog: React.FC<IRejectDialogProps> = (props) => {
    const noReason = !props.reason || props.reason.trim().length === 0;
    return (
        <>
            <Dialog
                hidden={!props.open || props.confirmOpen}
                onDismiss={props.onDismiss}
                dialogContentProps={{
                    type: DialogType.normal,
                    title: 'Reject Document',
                    subText: 'Are you sure you want to REJECT this document? This action cannot be undone.'
                }}
                modalProps={{ isBlocking: true, styles: { main: { maxWidth: 500 } } }}
            >
                <TextField
                    label="Reason for Rejection"
                    multiline
                    rows={3}
                    value={props.reason}
                    onChange={(e, val) => props.onReasonChange(val || '')}
                    placeholder="Please add comments..."
                    errorMessage={props.reasonError}
                />
                <DialogFooter>
                    <PrimaryButton onClick={props.onRequestConfirm} disabled={noReason || props.isSaving} styles={dangerButtonStyles}>
                        {props.isSaving ? <Spinner size={SpinnerSize.xSmall} styles={{ root: { marginRight: 8 } }} /> : null}
                        {props.isSaving ? "Rejecting..." : "Reject"}
                    </PrimaryButton>
                    <DefaultButton onClick={props.onDismiss} text="Cancel" disabled={props.isSaving} />
                </DialogFooter>
            </Dialog>

            <ConfirmDialog
                hidden={!props.confirmOpen}
                title="Reject this document?"
                danger
                message={`Are you sure you want to reject "${props.fileName}"? Your reason:`}
                consequences={[
                    props.isBatch
                        ? 'Only this document is rejected. The other documents in the batch are not affected.'
                        : 'The request stops here: approvers after you will not receive this document.',
                    'The requestor sees your reason in the approval log.',
                    'This cannot be undone.'
                ]}
                confirmText="Yes, reject"
                cancelText="Back"
                onConfirm={props.onConfirm}
                onCancel={props.onBack}
            >
                <Text block style={{ whiteSpace: 'pre-wrap', borderLeft: '3px solid #d13438', paddingLeft: 10, color: '#323130' }}>
                    {props.reason}
                </Text>
            </ConfirmDialog>
        </>
    );
};
