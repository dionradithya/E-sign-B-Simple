import * as React from 'react';
import { useState, useEffect, useMemo } from 'react';
import { SPFI } from '@pnp/sp';
import { DetailsList, IColumn, SelectionMode, Spinner, SpinnerSize, MessageBar, MessageBarType, PrimaryButton, SearchBox, Stack, Icon, Dialog, DialogType, DialogFooter, Text } from '@fluentui/react';
import { EsignDataService, IApprovalHistoryItem, APPROVAL_HISTORY_TOP } from '../../../common/services/EsignDataService';
import { RestoreService, IRestoreCheck } from '../../../common/services/RestoreService';
import { ConfirmDialog } from '../../../common/components/ConfirmDialog';
import { BatchNoticeBody } from '../../../common/components/BatchNotice';
import { IBatchNotice, explainSpError } from '../../../common/utils/BatchErrors';
import { getSiteUrlFromPath } from '../../../common/utils';
import SignatureLogDialog from '../../../extensions/initiateEsign/components/SignatureLogDialog';
import styles from './EsignTaskList.module.scss';
import { PAGE_SIZE, Pager, BatchChip, StepCell, formatDateTime, fileNameOf, secondaryButtonStyles, SectionTitle, getStatusBadgeStyle, countByBatch } from './TaskListShared';

type DecisionFilter = 'All' | 'Approved' | 'Rejected';

export interface IApprovalHistorySectionProps {
    /** eSign site */
    sp: SPFI;
    /** SharePoint user ID of the current user on the eSign site */
    userId: number;
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    context: any; // Web part context, for the Approval Log dialog
}

/**
 * My Approval History: the documents the user approved or rejected as approver (or as a delegate),
 * newest first, with a decision filter, a search box and PAGE_SIZE rows per page.
 */
export const ApprovalHistorySection: React.FC<IApprovalHistorySectionProps> = ({ sp, userId, context }) => {
    const [loading, setLoading] = useState<boolean>(true);
    const [error, setError] = useState<string>('');
    const [items, setItems] = useState<IApprovalHistoryItem[]>([]);
    const [batchIds, setBatchIds] = useState<Map<number, string>>(new Map());
    const [filter, setFilter] = useState<DecisionFilter>('All');
    const [search, setSearch] = useState<string>('');
    const [page, setPage] = useState<number>(1);
    // Withdraw Rejection: the row being checked/withdrawn, its confirmation, and the result notice
    const [reloadKey, setReloadKey] = useState<number>(0);
    const [busyTaskId, setBusyTaskId] = useState<number | null>(null);
    const [withdrawConfirm, setWithdrawConfirm] = useState<{ item: IApprovalHistoryItem; check: IRestoreCheck } | null>(null);
    const [notice, setNotice] = useState<IBatchNotice | null>(null);
    const [doneMessage, setDoneMessage] = useState<string>('');

    useEffect(() => {
        let active = true;
        const load = async (): Promise<void> => {
            try {
                const history = await EsignDataService.getMyApprovalHistory(sp, userId);
                if (!active) return;
                setItems(history);
                setLoading(false);
                const batches = await EsignDataService.getBatchIdsForProcesses(sp, history.map(h => h.processId));
                if (active) setBatchIds(batches);
            } catch (err) {
                console.error("Error fetching approval history", err);
                if (active) { setError("Approval history could not be loaded. Please refresh the page."); setLoading(false); }
            }
        };
        load().catch(console.error);
        return () => { active = false; };
    }, [sp, userId, reloadKey]);

    /** Withdraw Rejection: check first, explain when not possible, otherwise ask to confirm. */
    const startWithdraw = async (item: IApprovalHistoryItem): Promise<void> => {
        setBusyTaskId(item.taskId);
        try {
            const check = await RestoreService.checkWithdrawRejection(sp, item.taskId, !!item.decidedByMe, context);
            if (check.ok) setWithdrawConfirm({ item, check });
            else setNotice({ title: 'Rejection cannot be withdrawn', summary: 'The rejection cannot be taken back right now.', issues: check.issue ? [check.issue] : undefined });
        } finally {
            setBusyTaskId(null);
        }
    };

    const confirmWithdraw = async (): Promise<void> => {
        if (!withdrawConfirm) return;
        const { item, check } = withdrawConfirm;
        setWithdrawConfirm(null);
        setBusyTaskId(item.taskId);
        try {
            await RestoreService.withdrawRejection(sp, check, context.pageContext.user.displayName, userId);
            setDoneMessage(`Rejection of "${fileNameOf(item.fileRef)}" withdrawn. Refresh the page to see the document in My Pending Tasks.`);
            setReloadKey(k => k + 1);
        } catch (err) {
            console.error('Withdraw rejection failed', err);
            const why = explainSpError(err, 'request');
            setNotice({ title: 'Rejection could not be withdrawn', summary: `The withdrawal did not complete. ${why.cause}`, steps: [why.solution, 'Refresh the page to see the current status.'], detail: why.detail });
        } finally {
            setBusyTaskId(null);
        }
    };

    const counts = useMemo(() => ({
        All: items.length,
        Approved: items.filter(i => i.decision === 'Approved').length,
        Rejected: items.filter(i => i.decision === 'Rejected').length
    }), [items]);

    const filtered = useMemo(() => {
        const q = search.trim().toLowerCase();
        return items.filter(i => (filter === 'All' || i.decision === filter) &&
            (!q || [i.processTitle, fileNameOf(i.fileRef), i.requestorName || ''].some(v => v.toLowerCase().indexOf(q) !== -1)));
    }, [items, filter, search]);

    const batchCounts = useMemo(() => countByBatch(items.map(i => i.processId), batchIds), [items, batchIds]);
    const pageStart = (page - 1) * PAGE_SIZE;
    const paged = filtered.slice(pageStart, pageStart + PAGE_SIZE);

    const changeFilter = (next: DecisionFilter): void => { setFilter(next); setPage(1); };

    /** Opens the document; a non-downloadable one opens view-only (Embed.aspx), its UniqueId read on click. */
    const openDocument = async (item: IApprovalHistoryItem): Promise<void> => {
        const formattedRef = item.fileRef.startsWith('/') ? item.fileRef : `/${item.fileRef}`;
        const directUrl = window.location.origin + formattedRef.split('/').map(s => encodeURIComponent(s)).join('/');
        if (item.isDownloadable !== false) { window.open(directUrl, '_blank'); return; }
        // Opened before the await so the popup blocker treats it as part of the click
        const win = window.open('', '_blank');
        const uniqueId = await EsignDataService.getFileUniqueId(sp, item.fileRef);
        const url = uniqueId ? `${getSiteUrlFromPath(item.fileRef)}/_layouts/15/Embed.aspx?UniqueId=${uniqueId}` : directUrl;
        if (win) win.location.href = url; else window.open(url, '_blank');
    };

    const openLog = (item: IApprovalHistoryItem): void => {
        new SignatureLogDialog(item.fileRef, sp, context, `Approval Log - ${fileNameOf(item.fileRef)}`).show().catch(console.error);
    };

    const columns: IColumn[] = [
        { key: 'no', name: 'No', minWidth: 30, maxWidth: 30, onRender: (_item: IApprovalHistoryItem, index?: number) => <span>{pageStart + (index || 0) + 1}</span> },
        { key: 'processCode', name: 'Process Code', fieldName: 'processTitle', minWidth: 190, maxWidth: 210, isResizable: true },
        {
            key: 'batch', name: 'Batch', minWidth: 105, maxWidth: 125,
            onRender: (item: IApprovalHistoryItem) => {
                const batchId = batchIds.get(item.processId);
                return <BatchChip batchId={batchId} count={batchId ? batchCounts.get(batchId) : undefined} />;
            }
        },
        {
            key: 'fileName', name: 'File Name', minWidth: 150, maxWidth: 230, isResizable: true,
            onRender: (item: IApprovalHistoryItem) => <span title={fileNameOf(item.fileRef)}>{fileNameOf(item.fileRef)}</span>
        },
        {
            key: 'requestor', name: 'Requestor', minWidth: 100, maxWidth: 120, isResizable: true,
            onRender: (item: IApprovalHistoryItem) => <span title={item.requestorName}>{item.requestorName || '-'}</span>
        },
        {
            key: 'decision', name: 'My Decision', minWidth: 140, maxWidth: 160,
            onRender: (item: IApprovalHistoryItem) => {
                const note = item.onBehalfOf ? `for ${item.onBehalfOf}` : item.decidedBy ? `by ${item.decidedBy}` : '';
                const tooltip = [
                    item.onBehalfOf ? `Decided as delegate for ${item.onBehalfOf}` : '',
                    item.decidedBy ? `Decided by your delegate ${item.decidedBy}` : '',
                    item.comments ? `Comment: ${item.comments}` : ''
                ].filter(Boolean).join('\n');
                return (
                    <Stack horizontal verticalAlign="center" tokens={{ childrenGap: 6 }} title={tooltip || undefined}>
                        <span style={getStatusBadgeStyle(item.decision)}>{item.decision}</span>
                        {item.comments && <Icon iconName="Comment" style={{ color: '#605e5c', fontSize: 12 }} />}
                        {note && <span className={styles.stepWaiting} style={{ fontSize: 11, overflow: 'hidden', textOverflow: 'ellipsis' }}>{note}</span>}
                    </Stack>
                );
            }
        },
        {
            key: 'step', name: 'Step', minWidth: 70, maxWidth: 80,
            onRender: (item: IApprovalHistoryItem) => <StepCell step={item.step} total={item.totalSteps} />
        },
        {
            key: 'decidedOn', name: 'Decided On', minWidth: 105, maxWidth: 115,
            onRender: (item: IApprovalHistoryItem) => <span>{formatDateTime(item.decidedOn)}</span>
        },
        {
            key: 'documentStatus', name: 'Document Status', minWidth: 95, maxWidth: 105,
            onRender: (item: IApprovalHistoryItem) => item.documentStatus
                ? <span style={getStatusBadgeStyle(item.documentStatus)}>{item.documentStatus}</span>
                : <span style={{ color: '#a19f9d' }}>-</span>
        },
        {
            key: 'action', name: 'Action', minWidth: 250, maxWidth: 270,
            onRender: (item: IApprovalHistoryItem) => (
                <Stack horizontal tokens={{ childrenGap: 6 }}>
                    {item.fileRef && <PrimaryButton text="Document" onClick={() => { openDocument(item).catch(console.error); }} styles={secondaryButtonStyles} />}
                    {item.fileRef && <PrimaryButton text="Log" title="Approval Log" onClick={() => openLog(item)} styles={secondaryButtonStyles} />}
                    {item.decision === 'Rejected' && item.documentStatus === 'Rejected' && item.decidedByMe && (
                        <PrimaryButton
                            text={busyTaskId === item.taskId ? 'Checking...' : 'Withdraw'}
                            title="Withdraw your rejection and decide again"
                            disabled={busyTaskId !== null}
                            onClick={() => { startWithdraw(item).catch(console.error); }}
                            styles={secondaryButtonStyles}
                        />
                    )}
                </Stack>
            )
        }
    ];

    const filterButton = (value: DecisionFilter): JSX.Element => (
        <button
            key={value}
            type="button"
            className={`${styles.filterChip} ${filter === value ? styles.filterChipActive : ''}`}
            aria-pressed={filter === value}
            onClick={() => changeFilter(value)}
        >
            {value} <span className={styles.filterCount}>{counts[value]}</span>
        </button>
    );

    return (
        <div>
            <SectionTitle
                title="My Approval History"
                count={items.length}
                subtitle={`Documents you approved or rejected as approver, newest first${items.length >= APPROVAL_HISTORY_TOP ? ` (latest ${APPROVAL_HISTORY_TOP})` : ''}.`}
            />
            {doneMessage && (
                <MessageBar messageBarType={MessageBarType.success} onDismiss={() => setDoneMessage('')} styles={{ root: { marginBottom: 10 } }}>{doneMessage}</MessageBar>
            )}

            {/* Withdraw Rejection confirmation */}
            <ConfirmDialog
                hidden={!withdrawConfirm}
                title="Withdraw your rejection?"
                message={withdrawConfirm
                    ? `Are you sure you want to withdraw your rejection of "${fileNameOf(withdrawConfirm.item.fileRef)}" (${withdrawConfirm.item.processTitle})?`
                    : ''}
                consequences={[
                    'The request becomes active again, and a new task for this document appears in your Pending Tasks so you can decide again.',
                    ...(withdrawConfirm && withdrawConfirm.check.inBatch
                        ? [withdrawConfirm.check.catchUp
                            ? 'The rest of the batch has already moved on. This document stays in the same batch and catches up after your new decision.'
                            : 'The document rejoins its batch; the batch waits for your new decision before moving on.']
                        : []),
                    'Your rejection stays in the history and the Activity Log records that you withdrew it.',
                    'The requestor is told that the rejection was withdrawn.',
                    'Notes or drawings you added when rejecting stay on the document.'
                ]}
                confirmText="Yes, withdraw"
                cancelText="No"
                onConfirm={() => { confirmWithdraw().catch(console.error); }}
                onCancel={() => setWithdrawConfirm(null)}
            />

            {/* Why a withdrawal is not possible */}
            <Dialog
                hidden={!notice}
                onDismiss={() => setNotice(null)}
                dialogContentProps={{ type: DialogType.normal, title: notice?.title }}
                modalProps={{ isBlocking: false, styles: { main: { maxWidth: 560 } } }}
            >
                {notice && <BatchNoticeBody notice={notice} />}
                <DialogFooter>
                    <PrimaryButton text="OK" onClick={() => setNotice(null)} />
                </DialogFooter>
            </Dialog>

            {busyTaskId !== null && !withdrawConfirm && <Text variant="small" style={{ color: '#605e5c' }}>Working on it...</Text>}
            {loading && <Spinner size={SpinnerSize.medium} label="Loading approval history..." />}
            {!loading && error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
            {!loading && !error && items.length === 0 && (
                <MessageBar messageBarType={MessageBarType.info}>You have not approved or rejected any document yet.</MessageBar>
            )}
            {!loading && !error && items.length > 0 && (
                <>
                    <Stack horizontal horizontalAlign="space-between" verticalAlign="center" wrap tokens={{ childrenGap: 10 }} style={{ marginBottom: 10 }}>
                        <Stack horizontal tokens={{ childrenGap: 6 }} role="group" aria-label="Filter by decision">
                            {(['All', 'Approved', 'Rejected'] as DecisionFilter[]).map(filterButton)}
                        </Stack>
                        <SearchBox
                            placeholder="Search process code, file or requestor"
                            value={search}
                            onChange={(_e, value) => { setSearch(value || ''); setPage(1); }}
                            styles={{ root: { width: 300, maxWidth: '100%' } }}
                        />
                    </Stack>
                    {filtered.length === 0 ? (
                        <MessageBar messageBarType={MessageBarType.info}>No decisions match the filter.</MessageBar>
                    ) : (
                        <>
                            <div className={styles.tableCard}>
                                <DetailsList items={paged} columns={columns} selectionMode={SelectionMode.none} layoutMode={1} />
                            </div>
                            <Pager page={page} totalItems={filtered.length} itemLabel="decisions" onPageChange={setPage} />
                        </>
                    )}
                </>
            )}
        </div>
    );
};
