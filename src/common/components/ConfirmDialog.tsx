import * as React from 'react';
import { Dialog, DialogType, DialogFooter, PrimaryButton, DefaultButton, Text, Stack, IButtonStyles } from '@fluentui/react';

/** Red primary button for destructive confirmations (reject, cancel). */
export const dangerButtonStyles: IButtonStyles = {
    root: { backgroundColor: '#d13438', borderColor: '#d13438' },
    rootHovered: { backgroundColor: '#a4262c', borderColor: '#a4262c' },
    rootPressed: { backgroundColor: '#a4262c', borderColor: '#a4262c' }
};

export interface IConfirmContentProps {
    /** What is about to happen, in one or two sentences */
    message: React.ReactNode;
    /** What happens after confirming, one point per line */
    consequences?: string[];
    /** Extra content between the message and the consequences (e.g. the reject reason) */
    children?: React.ReactNode;
}

/** Body of a confirmation: the action, any extra content, then "What happens next". */
export const ConfirmContent: React.FC<IConfirmContentProps> = ({ message, consequences, children }) => (
    <Stack tokens={{ childrenGap: 12 }} style={{ maxWidth: 520 }}>
        <Text block>{message}</Text>
        {children}
        {consequences && consequences.length > 0 && (
            <div>
                <Text block style={{ fontWeight: 600 }}>What happens next</Text>
                <ul style={{ margin: '4px 0 0', paddingLeft: 20 }}>
                    {consequences.map((c, i) => <li key={i}><Text variant="small">{c}</Text></li>)}
                </ul>
            </div>
        )}
    </Stack>
);

export interface IConfirmDialogProps extends IConfirmContentProps {
    hidden: boolean;
    title: string;
    confirmText: string;
    cancelText?: string;
    /** Red confirm button, for actions that cannot be undone */
    danger?: boolean;
    onConfirm: () => void;
    onCancel: () => void;
}

/** "Are you sure?" dialog that says what the action does before it runs. */
export const ConfirmDialog: React.FC<IConfirmDialogProps> = (props) => (
    <Dialog
        hidden={props.hidden}
        onDismiss={props.onCancel}
        dialogContentProps={{ type: DialogType.normal, title: props.title }}
        modalProps={{ isBlocking: true, styles: { main: { maxWidth: 560, minWidth: 'min(480px, 92vw)' } } }}
    >
        <ConfirmContent message={props.message} consequences={props.consequences}>{props.children}</ConfirmContent>
        <DialogFooter>
            <PrimaryButton text={props.confirmText} onClick={props.onConfirm} styles={props.danger ? dangerButtonStyles : undefined} />
            <DefaultButton text={props.cancelText || 'Back'} onClick={props.onCancel} />
        </DialogFooter>
    </Dialog>
);
