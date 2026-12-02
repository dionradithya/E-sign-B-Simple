import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { BaseDialog, IDialogConfiguration } from '@microsoft/sp-dialog';
import { SPFI } from '@pnp/sp';
import {
    DialogContent, DialogFooter, PrimaryButton, DefaultButton, MessageBar, MessageBarType, Spinner, SpinnerSize,
    NormalPeoplePicker, IPersonaProps, Stack, Text
} from '@fluentui/react';
import { ApproverChangeService, IApproverRoute, IRouteStep } from '../../../common/services/ApproverChangeService';
import { ApprovalService, IApprovalMapItem } from '../../../common/services/ApprovalService';
import { BatchNoticeBody } from '../../../common/components/BatchNotice';

interface IManageApproversProps {
    sp: SPFI;
    fileRef: string;
    fileName: string;
    userEmail: string;
    userName: string;
    isAdmin: boolean;
    onClose: () => void;
    /** Called after each successful change or removal */
    onChanged: () => void;
}

type PendingAction = { kind: 'change'; step: number } | { kind: 'remove'; step: number };

const STATUS_STYLE: Record<IRouteStep['status'], React.CSSProperties> = {
    Approved: { backgroundColor: 'rgba(16, 124, 16, 0.1)', color: '#107c10' },
    Pending: { backgroundColor: 'rgba(0, 120, 212, 0.1)', color: '#005a9e' },
    Waiting: { backgroundColor: '#f3f2f1', color: '#605e5c' }
};

const pill = (status: IRouteStep['status']): JSX.Element => (
    <span style={{ ...STATUS_STYLE[status], padding: '2px 8px', borderRadius: 12, fontSize: 12, fontWeight: 600, whiteSpace: 'nowrap' }}>{status}</span>
);

const formatDate = (value?: string): string => (value
    ? new Date(value).toLocaleString('en-GB', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' })
    : '');

/** Lists the approval route and lets the requestor or an admin change or remove approvers who have not decided yet. */
const ManageApprovers: React.FC<IManageApproversProps> = ({ sp, fileRef, fileName, userEmail, userName, isAdmin, onClose, onChanged }) => {
    const [route, setRoute] = React.useState<IApproverRoute | undefined>();
    const [approvalMap, setApprovalMap] = React.useState<IApprovalMapItem[]>([]);
    const [action, setAction] = React.useState<PendingAction | undefined>();
    const [picked, setPicked] = React.useState<IPersonaProps[]>([]);
    const [saving, setSaving] = React.useState(false);
    const [error, setError] = React.useState('');
    const [done, setDone] = React.useState('');

    const reload = React.useCallback(async (): Promise<void> => {
        setRoute(undefined);
        setRoute(await ApproverChangeService.load(sp, fileRef, userEmail, isAdmin));
    }, [sp, fileRef, userEmail, isAdmin]);

    React.useEffect(() => {
        reload().catch(console.error);
        new ApprovalService(sp).getApprovalMap().then(setApprovalMap).catch(console.error);
    }, [reload, sp]);

    const startAction = (next: PendingAction): void => { setAction(next); setPicked([]); setError(''); setDone(''); };

    const resolveSuggestions = (filter: string): IPersonaProps[] => {
        const q = filter.toLowerCase();
        const taken = (route?.steps || []).map(s => s.email.toLowerCase());
        return approvalMap
            .filter(m => m.Approver && taken.indexOf((m.Approver.EMail || '').toLowerCase()) === -1)
            .filter(m => m.Approver.Title.toLowerCase().indexOf(q) !== -1 || (m.Approver.EMail || '').toLowerCase().indexOf(q) !== -1)
            .slice(0, 15)
            .map(m => ({ key: String(m.Id), text: m.Approver.Title, secondaryText: m.Title, tertiaryText: m.Approver.EMail }));
    };

    const confirmAction = async (): Promise<void> => {
        if (!route || !action) return;
        const target = (route.steps || [])[action.step - 1];
        setSaving(true);
        setError('');
        try {
            const actor = await sp.web.currentUser();
            if (action.kind === 'change') {
                const person = approvalMap.filter(m => String(m.Id) === String(picked[0]?.key))[0];
                if (!person) throw new Error('Select the new approver first.');
                await ApproverChangeService.changeApprover(sp, route, action.step, person, userName, actor.Id);
                setDone(`Step ${action.step} is now assigned to ${person.Approver.Title} (was ${target.name}).`);
            } else {
                await ApproverChangeService.removeApprover(sp, route, action.step, userName, actor.Id);
                const wasLast = action.step === (route.steps || []).length && target.status === 'Pending';
                setDone(wasLast
                    ? `${target.name} was removed. The approval flow now completes the request; refresh the library in a few minutes.`
                    : `${target.name} was removed from step ${action.step}.`);
            }
            onChanged();
            setAction(undefined);
            await reload();
        } catch (err) {
            console.error('[ManageApprovers] Change failed', err);
            setError(err instanceof Error ? err.message : String(err));
        } finally {
            setSaving(false);
        }
    };

    if (!route) return <Spinner size={SpinnerSize.medium} label="Loading approvers..." />;
    if (!route.ok) {
        return (
            <>
                {done && <MessageBar messageBarType={MessageBarType.success} styles={{ root: { marginBottom: 10 } }}>{done}</MessageBar>}
                <BatchNoticeBody notice={{ title: '', summary: 'The approvers cannot be changed right now.', issues: route.issue ? [route.issue] : undefined }} />
                <DialogFooter><PrimaryButton text="Close" onClick={onClose} /></DialogFooter>
            </>
        );
    }

    const steps = route.steps || [];
    const actionTarget = action ? steps[action.step - 1] : undefined;
    const removeNote = (step: IRouteStep): string => {
        if (step.status === 'Waiting') return `${step.name} is taken out of the route. The approvers after them move up one step.`;
        if (step.step < steps.length) return `${step.name}'s task goes to ${steps[step.step].name}, who moves up to step ${step.step}.`;
        return `${step.name}'s task is canceled. All other approvers have approved, so the request is completed as Approved.`;
    };

    return (
        <>
            <Text block variant="small" styles={{ root: { color: '#605e5c', marginBottom: 10 } }}>
                {fileName}{route.processTitle ? ` · ${route.processTitle}` : ''}{route.inBatch ? ' · batch document' : ''}
            </Text>
            {done && <MessageBar messageBarType={MessageBarType.success} styles={{ root: { marginBottom: 10 } }}>{done}</MessageBar>}

            <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 13 }}>
                <thead>
                    <tr style={{ textAlign: 'left', color: '#605e5c', borderBottom: '1px solid #edebe9' }}>
                        <th style={{ padding: '6px 4px', width: 44 }}>Step</th>
                        <th style={{ padding: '6px 4px' }}>Approver</th>
                        <th style={{ padding: '6px 4px', width: 90 }}>Status</th>
                        <th style={{ padding: '6px 4px', width: 150 }} />
                    </tr>
                </thead>
                <tbody>
                    {steps.map(s => {
                        const blocker = ApproverChangeService.removeBlocker(route, s.step);
                        const isTarget = action && action.step === s.step;
                        return (
                            <tr key={s.step} style={{ borderBottom: '1px solid #f3f2f1', backgroundColor: isTarget ? '#f3f9fd' : undefined }}>
                                <td style={{ padding: '6px 4px', fontWeight: 600 }}>{s.step} of {steps.length}</td>
                                <td style={{ padding: '6px 4px' }}>
                                    {s.name}
                                    {s.decidedOn && <div style={{ fontSize: 11, color: '#8a8886' }}>Approved {formatDate(s.decidedOn)}</div>}
                                </td>
                                <td style={{ padding: '6px 4px' }}>{pill(s.status)}</td>
                                <td style={{ padding: '6px 4px', textAlign: 'right', whiteSpace: 'nowrap' }}>
                                    {s.status !== 'Approved' && (
                                        <>
                                            <DefaultButton text="Change" disabled={saving} onClick={() => startAction({ kind: 'change', step: s.step })}
                                                styles={{ root: { height: 26, minWidth: 0, padding: '0 10px', fontSize: 12, marginRight: 6 } }} />
                                            <DefaultButton text="Remove" disabled={saving || !!blocker} title={blocker}
                                                onClick={() => startAction({ kind: 'remove', step: s.step })}
                                                styles={{ root: { height: 26, minWidth: 0, padding: '0 10px', fontSize: 12, borderColor: blocker ? undefined : '#a80000', color: blocker ? undefined : '#a80000' } }} />
                                        </>
                                    )}
                                </td>
                            </tr>
                        );
                    })}
                </tbody>
            </table>

            {action && actionTarget && (
                <Stack tokens={{ childrenGap: 8 }} styles={{ root: { marginTop: 14, padding: 12, border: '1px solid #edebe9', borderRadius: 4, backgroundColor: '#faf9f8' } }}>
                    {action.kind === 'change' ? (
                        <>
                            <Text styles={{ root: { fontWeight: 600 } }}>Change the approver of step {action.step} ({actionTarget.name})</Text>
                            <NormalPeoplePicker
                                onResolveSuggestions={resolveSuggestions}
                                getTextFromItem={(p: IPersonaProps) => p.text || ''}
                                selectedItems={picked}
                                onChange={(items?: IPersonaProps[]) => setPicked((items || []).slice(-1))}
                                itemLimit={1}
                                pickerSuggestionsProps={{ suggestionsHeaderText: 'Approval Map', noResultsFoundText: 'No approver found in the Approval Map' }}
                                inputProps={{ placeholder: 'Search by name or email...' }}
                            />
                            <Text variant="small" styles={{ root: { color: '#605e5c' } }}>
                                {actionTarget.status === 'Pending'
                                    ? 'The task moves to the new approver (with their delegate and secretary from the Approval Map). They find it in My Pending Tasks; their signature boxes stay where they are.'
                                    : 'The new approver takes this step when the request reaches it; their signature boxes stay where they are.'}
                            </Text>
                        </>
                    ) : (
                        <>
                            <Text styles={{ root: { fontWeight: 600, color: '#a80000' } }}>Remove {actionTarget.name} from step {action.step}?</Text>
                            <Text variant="small">{removeNote(actionTarget)} This is recorded in the Activity Log and cannot be undone.</Text>
                        </>
                    )}
                    {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
                    <Stack horizontal tokens={{ childrenGap: 8 }}>
                        <PrimaryButton
                            text={saving ? 'Saving...' : action.kind === 'change' ? 'Change approver' : 'Remove approver'}
                            disabled={saving || (action.kind === 'change' && picked.length === 0)}
                            onClick={() => { confirmAction().catch(console.error); }}
                        />
                        <DefaultButton text="Cancel" disabled={saving} onClick={() => setAction(undefined)} />
                    </Stack>
                </Stack>
            )}

            <DialogFooter><DefaultButton text="Close" disabled={saving} onClick={onClose} /></DialogFooter>
        </>
    );
};

/** Manage Approvers dialog of the document library (active request, requestor or eSign admin). */
export default class ManageApproversDialog extends BaseDialog {
    /** True when an approver was changed or removed (the library is refreshed then) */
    public changed = false;

    constructor(private readonly _props: Omit<IManageApproversProps, 'onClose' | 'onChanged'>) {
        super();
    }

    public render(): void {
        ReactDOM.render(
            <DialogContent title="Manage Approvers" onDismiss={this._close} showCloseButton={true}
                styles={{ content: { width: 640, maxWidth: '95vw' } }}>
                <ManageApprovers {...this._props} onClose={this._close} onChanged={() => { this.changed = true; }} />
            </DialogContent>,
            this.domElement
        );
    }

    public getConfig(): IDialogConfiguration {
        return { isBlocking: true };
    }

    private _close = (): void => {
        this.close().catch(console.error);
    }

    protected onAfterClose(): void {
        super.onAfterClose();
        ReactDOM.unmountComponentAtNode(this.domElement);
    }
}
