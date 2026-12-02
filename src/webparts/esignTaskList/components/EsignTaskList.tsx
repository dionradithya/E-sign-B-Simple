import * as React from 'react';
import { useState, useEffect, useMemo, useRef } from 'react';
import styles from './EsignTaskList.module.scss';
import type { IEsignTaskListProps } from './IEsignTaskListProps';
import { escape } from '@microsoft/sp-lodash-subset';
import { SPFI } from '@pnp/sp';
import { getSP } from '../../../common/pnpjsConfig';
import { EsignDataService, ICcBatch, ICcBatchDocument, IProcessProgress } from '../../../common/services/EsignDataService';
import { TENANT_DOMAIN, SITES_ESIGN } from '../../../common/constants';
import { getSiteUrlFromPath } from '../../../common/utils';
import {
    DetailsList,
    IColumn,
    IGroup,
    IDetailsGroupDividerProps,
    SelectionMode,
    Spinner,
    SpinnerSize,
    Text,
    Stack,
    MessageBar,
    MessageBarType,
    PrimaryButton,
    SearchBox,
    Icon
} from '@fluentui/react';
import { PAGE_SIZE, Pager, BatchChip, batchColor, batchLabel, StepCell, formatDateTime, fileNameOf, taskEditUrl, countByBatch, secondaryButtonStyles, primaryButtonStyles, SectionTitle, getStatusBadgeStyle } from './TaskListShared';
import { ApprovalHistorySection } from './ApprovalHistorySection';

interface IProcessingRequest {
    Id: number;
    Title: string;
    Status: string;
    Created: string;
    FileRef0?: string;
    Requestor?: {
        Id: number;
        Title: string;
    };
}

/** A document row of the Finance Batches (CC) table. */
interface ICcRow extends ICcBatchDocument {
    batchId: string;
    position: number;
}

/** True when the query is empty or any of the values contains it (case-insensitive). */
const matchesSearch = (query: string, values: (string | undefined)[]): boolean => {
    const q = query.trim().toLowerCase();
    return !q || values.some(v => !!v && v.toLowerCase().indexOf(q) !== -1);
};

/** Search box placed under a section title, right-aligned like the one in My Approval History. */
const SectionSearch: React.FC<{ placeholder: string; value: string; onChange: (value: string) => void }> = ({ placeholder, value, onChange }) => (
    <Stack horizontal horizontalAlign="end" style={{ marginBottom: 10 }}>
        <SearchBox
            placeholder={placeholder}
            value={value}
            onChange={(_e, next) => onChange(next || '')}
            styles={{ root: { width: 300, maxWidth: '100%' } }}
        />
    </Stack>
);

const EsignTaskList: React.FC<IEsignTaskListProps> = (props) => {
    const {
        hasTeamsContext,
    } = props;

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const [tasks, setTasks] = useState<any[]>([]);
    const [processingRequests, setProcessingRequests] = useState<IProcessingRequest[]>([]);
    const [loading, setLoading] = useState<boolean>(true);
    const [currentUserId, setCurrentUserId] = useState<number | null>(null);
    const [taskPage, setTaskPage] = useState<number>(1);
    const [requestPage, setRequestPage] = useState<number>(1);
    const [taskSearch, setTaskSearch] = useState<string>('');
    const [requestSearch, setRequestSearch] = useState<string>('');

    // Batch and progress details, loaded after the lists so the lists show at once
    const [detailsLoading, setDetailsLoading] = useState<boolean>(true);
    const [batchIds, setBatchIds] = useState<Map<number, string>>(new Map());
    const [requestProgress, setRequestProgress] = useState<Map<number, IProcessProgress>>(new Map());

    // FIN_CC: active Finance batches
    const [isFinCc, setIsFinCc] = useState<boolean>(false);
    const [ccLoading, setCcLoading] = useState<boolean>(false);
    const [ccError, setCcError] = useState<string>('');
    const [ccBatches, setCcBatches] = useState<ICcBatch[]>([]);
    const [ccProgress, setCcProgress] = useState<Map<number, IProcessProgress>>(new Map());
    const [ccPage, setCcPage] = useState<number>(1);

    // eSign site (Tasks, Approvals Process, Approval Map), shared with the approval history section
    const esignSp = useMemo(() => getSP(props.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`), [props.context]);

    const mountedRef = useRef<boolean>(true);
    useEffect(() => () => { mountedRef.current = false; }, []);

    // Search: process code, file name, requestor/task title or status, matched case-insensitively
    const filteredTasks = useMemo(
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        () => tasks.filter((t: any) => matchesSearch(taskSearch, [
            t.ProcessID?.Title, fileNameOf(t.ProcessID?.FileRef0), t.ProcessID?.Requestor?.Title, t.Title
        ])),
        [tasks, taskSearch]
    );
    const filteredRequests = useMemo(
        () => processingRequests.filter(r => matchesSearch(requestSearch, [r.Title, fileNameOf(r.FileRef0), r.Status])),
        [processingRequests, requestSearch]
    );

    const taskPageStart = (taskPage - 1) * PAGE_SIZE;
    const pagedTasks = filteredTasks.slice(taskPageStart, taskPageStart + PAGE_SIZE);
    const requestPageStart = (requestPage - 1) * PAGE_SIZE;
    const pagedRequests = filteredRequests.slice(requestPageStart, requestPageStart + PAGE_SIZE);

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const taskProcessIds: number[] = tasks.map((t: any) => (t.ProcessID ? t.ProcessID.Id : 0)).filter((id: number) => !!id);
    const requestBatchCounts = useMemo(() => countByBatch(processingRequests.map(r => r.Id), batchIds), [processingRequests, batchIds]);
    const taskBatchCounts = useMemo(() => countByBatch(taskProcessIds, batchIds), [tasks, batchIds]); // eslint-disable-line react-hooks/exhaustive-deps

    /** The current user's own Pending task per process (from My Pending Tasks): those documents need their action. */
    const myTaskByProcess = useMemo(() => {
        const map = new Map<number, number>();
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        tasks.forEach((t: any) => { if (t.ProcessID && !map.has(t.ProcessID.Id)) map.set(t.ProcessID.Id, t.Id); });
        return map;
    }, [tasks]);

    /** Batch and progress details for My Active Requests and My Pending Tasks. Failures only leave the columns empty. */
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const loadDetails = async (sp: SPFI, taskItems: any[], requests: IProcessingRequest[]): Promise<void> => {
        const requestIds = requests.map(r => r.Id);
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const ids = requestIds.concat(taskItems.map((t: any) => (t.ProcessID ? t.ProcessID.Id : 0)).filter((id: number) => !!id));
        const [batchMap, progressMap] = await Promise.all([
            EsignDataService.getBatchIdsForProcesses(sp, ids),
            EsignDataService.getProcessProgress(sp, requestIds)
        ]);
        if (!mountedRef.current) return;
        setBatchIds(batchMap);
        setRequestProgress(progressMap);
        setDetailsLoading(false);
    };

    /** FIN_CC users: active Finance batches with the progress of each document. Others see nothing. */
    const loadCcBatches = async (sp: SPFI, userId: number): Promise<void> => {
        if (!(await EsignDataService.hasFinCcRole(sp, userId)) || !mountedRef.current) return;
        setIsFinCc(true);
        setCcLoading(true);
        try {
            const batches = await EsignDataService.getActiveFinanceBatches(sp);
            const docIds = batches.reduce((all: number[], b) => all.concat(b.documents.map(d => d.Id)), []);
            const progressMap = await EsignDataService.getProcessProgress(sp, docIds);
            if (!mountedRef.current) return;
            setCcBatches(batches);
            setCcProgress(progressMap);
        } catch (err) {
            console.error("Error fetching Finance batches", err);
            if (mountedRef.current) setCcError("Finance batches could not be loaded. Please refresh the page.");
        } finally {
            if (mountedRef.current) setCcLoading(false);
        }
    };

    useEffect(() => {
        const fetchData = async (): Promise<void> => {
            const requestUrl = `${TENANT_DOMAIN}/${SITES_ESIGN}`;
            const sp = getSP(props.context, requestUrl);
            try {
                // Parallel Fetch: Tasks, Processing Requests and Current User
                const [user, data, requests] = await Promise.all([
                    sp.web.currentUser(),
                    EsignDataService.getPendingTasksForCurrentUser(sp),
                    EsignDataService.getMyProcessingRequests(sp)
                ]);
                if (!mountedRef.current) return;

                setCurrentUserId(user.Id);
                setTasks(data);
                setProcessingRequests(requests);
                setLoading(false);

                // Details and the FIN_CC section load in the background
                loadDetails(sp, data, requests).catch(err => {
                    console.error("Error fetching batch details", err);
                    if (mountedRef.current) setDetailsLoading(false);
                });
                loadCcBatches(sp, user.Id).catch(err => console.error("Error checking the FIN_CC role", err));

            } catch (err) {
                console.error("Error fetching tasks or user", err);
            } finally {
                if (mountedRef.current) setLoading(false);
            }
        };

        fetchData().catch(console.error);
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [props.context]);

    const handleOpenDocument = (fileRef: string, isDownloadableStr?: string | boolean, fileGuid?: string): void => {
        const origin = window.location.origin;
        // Check if fileRef starts with /
        const formattedRef = fileRef.startsWith('/') ? fileRef : `/${fileRef}`;

        const isDownloadable = isDownloadableStr !== 'false' && isDownloadableStr !== false;

        let url = "";

        if (!isDownloadable && fileGuid) {
            // Construct view-only embedded link using UniqueId (GUID)
            // Example: https://kpccoid.sharepoint.com/sites/DMS/_layouts/15/Embed.aspx?UniqueId=4cfd894a-55b4-4f36-99d6-bd59588ca120
            const siteUrl = getSiteUrlFromPath(fileRef);
            url = `${siteUrl}/_layouts/15/Embed.aspx?UniqueId=${fileGuid}`;
        } else {
            // Standard open (allows downloads) or fallback if GUID is missing
            const encodedRef = formattedRef.split('/').map(s => encodeURIComponent(s)).join('/');
            url = origin + encodedRef;
        }

        window.open(url, '_blank');
    };

    const handleOpenFolder = (fileRef: string): void => {
        const origin = window.location.origin;
        const formattedRef = fileRef.startsWith('/') ? fileRef : `/${fileRef}`;

        const lastSlashIndex = formattedRef.lastIndexOf('/');
        const folderRef = lastSlashIndex > -1 ? formattedRef.substring(0, lastSlashIndex) : formattedRef;

        // Encode segments. Special case: Spacing in folder names needs careful handling or just standard URI processing.
        // SharePoint folders usually handled well with encodeURI or split/encodeURIComponent.
        // Let's stick to the proven split/join method.
        const encodedRef = folderRef.split('/').map(s => encodeURIComponent(s)).join('/');

        window.open(origin + encodedRef, '_blank');
    };

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const getActionButtonText = (assignedTo: any[]): string => {
        if (!currentUserId || !assignedTo || assignedTo.length === 0) return "Open";

        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const userIndex = assignedTo.findIndex((u: any) => u.Id === currentUserId);

        if (userIndex === 0) {
            return "Execute Task";
        } else if (userIndex > 0) {
            return "Execute Delegation";
        }

        return "Open";
    };

    const requestColumns: IColumn[] = [
        {
            key: 'no',
            name: 'No',
            fieldName: 'no',
            minWidth: 30,
            maxWidth: 30,
            // Continue numbering across pages
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            onRender: (item: any, index?: number) => <span>{requestPageStart + (index || 0) + 1}</span>
        },
        {
            key: 'processCode',
            name: 'Process Code',
            fieldName: 'Title',
            minWidth: 190,
            maxWidth: 210,
            isResizable: true,
        },
        {
            key: 'batch',
            name: 'Batch',
            minWidth: 110,
            maxWidth: 130,
            onRender: (item: IProcessingRequest) => {
                const batchId = batchIds.get(item.Id);
                return detailsLoading ? <span style={{ color: '#a19f9d' }}>…</span> : <BatchChip batchId={batchId} count={batchId ? requestBatchCounts.get(batchId) : undefined} />;
            }
        },
        {
            key: 'fileName',
            name: 'File Name',
            minWidth: 150,
            maxWidth: 240,
            isResizable: true,
            onRender: (item: IProcessingRequest) => <span title={fileNameOf(item.FileRef0)}>{fileNameOf(item.FileRef0)}</span>
        },
        {
            key: 'currentStep',
            name: 'Current Step',
            minWidth: 170,
            maxWidth: 220,
            isResizable: true,
            onRender: (item: IProcessingRequest) => {
                const progress = requestProgress.get(item.Id);
                return <StepCell loading={detailsLoading} step={progress?.step} total={progress?.totalSteps} waitingFor={progress?.waitingFor} />;
            }
        },
        {
            key: 'status',
            name: 'Status',
            fieldName: 'Status',
            minWidth: 80,
            maxWidth: 80,
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            onRender: (item: any) => <span style={getStatusBadgeStyle(item.Status)}>{item.Status}</span>
        },
        {
            key: 'created',
            name: 'Created',
            fieldName: 'Created',
            minWidth: 100,
            maxWidth: 110,
            onRender: (item: IProcessingRequest) => <span>{formatDateTime(item.Created)}</span>
        },
        {
            key: 'action',
            name: 'Action',
            minWidth: 110,
            maxWidth: 130,
            onRender: (item: IProcessingRequest) => {
                if (!item.FileRef0) return null;
                return (
                    <PrimaryButton
                        text="View Document"
                        onClick={() => handleOpenFolder(item.FileRef0 as string)}
                        styles={secondaryButtonStyles}
                    />
                );
            }
        }
    ];

    const columns: IColumn[] = [
        {
            key: 'no',
            name: 'No',
            fieldName: 'no',
            minWidth: 30,
            maxWidth: 30,
            // Continue numbering across pages
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            onRender: (item: any, index?: number) => <span>{taskPageStart + (index || 0) + 1}</span>
        },
        {
            key: 'processCode',
            name: 'Process Code',
            fieldName: 'processCode',
            minWidth: 190,
            maxWidth: 210,
            isResizable: true,
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            onRender: (item: any) => <span>{item.ProcessID?.Title || "-"}</span>
        },
        {
            key: 'batch',
            name: 'Batch',
            minWidth: 110,
            maxWidth: 130,
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            onRender: (item: any) => {
                const batchId = item.ProcessID ? batchIds.get(item.ProcessID.Id) : undefined;
                return detailsLoading ? <span style={{ color: '#a19f9d' }}>…</span> : <BatchChip batchId={batchId} count={batchId ? taskBatchCounts.get(batchId) : undefined} />;
            }
        },
        {
            key: 'requestor',
            name: 'Requestor',
            fieldName: 'requestor',
            minWidth: 100,
            maxWidth: 120,
            isResizable: true,
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            onRender: (item: any) => <span title={item.ProcessID?.Requestor?.Title}>{item.ProcessID?.Requestor?.Title || "-"}</span>
        },
        {
            key: 'taskTitle',
            name: 'Task Title',
            fieldName: 'Title',
            minWidth: 100,
            maxWidth: 200,
            isResizable: true,
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            onRender: (item: any) => <span title={item.Title}>{item.Title}</span>
        },
        {
            key: 'currentStep',
            name: 'Your Step',
            minWidth: 90,
            maxWidth: 100,
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            onRender: (item: any) => {
                const step = parseInt(item.StepApprover, 10);
                const total = parseInt(item.TotalApprover, 10);
                return <StepCell step={isNaN(step) ? undefined : step} total={isNaN(total) ? undefined : total} />;
            }
        },
        {
            key: 'created',
            name: 'Created',
            fieldName: 'Created',
            minWidth: 100,
            maxWidth: 110,
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            onRender: (item: any) => <span>{formatDateTime(item.Created)}</span>
        },
        {
            key: 'action',
            name: 'Action',
            minWidth: 230,
            maxWidth: 250,
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            onRender: (item: any) => {
                const actionText = getActionButtonText(item.AssignedTo);

                return (
                    <Stack horizontal tokens={{ childrenGap: 8 }}>
                        {item.ProcessID?.FileRef0 && (
                            <PrimaryButton
                                text="View Document"
                                onClick={() => handleOpenDocument(item.ProcessID.FileRef0, item.ProcessID.isDownloadable, item.ProcessID.GUID)}
                                styles={secondaryButtonStyles}
                            />
                        )}
                        <PrimaryButton
                            text={actionText}
                            onClick={() => window.open(taskEditUrl(item.Id), '_blank')}
                            styles={primaryButtonStyles}
                        />
                    </Stack>
                );
            }
        }
    ];

    // --- Finance Batches (CC): one table, one group per batch, PAGE_SIZE batches per page ---
    const ccPageStart = (ccPage - 1) * PAGE_SIZE;
    const { ccItems, ccGroups } = useMemo(() => {
        const items: ICcRow[] = [];
        const groups: IGroup[] = [];
        ccBatches.slice(ccPageStart, ccPageStart + PAGE_SIZE).forEach(batch => {
            groups.push({ key: batch.batchId, name: batchLabel(batch.batchId), startIndex: items.length, count: batch.documents.length, data: batch });
            batch.documents.forEach((doc, i) => items.push({ ...doc, batchId: batch.batchId, position: i + 1 }));
        });
        return { ccItems: items, ccGroups: groups };
    }, [ccBatches, ccPageStart]);

    const ccActionTotal = useMemo(
        () => ccBatches.reduce((n, b) => n + b.documents.filter(d => myTaskByProcess.has(d.Id)).length, 0),
        [ccBatches, myTaskByProcess]
    );

    const ccColumns: IColumn[] = [
        {
            key: 'no',
            name: 'No',
            minWidth: 30,
            maxWidth: 30,
            onRender: (item: ICcRow) => <span>{item.position}</span>
        },
        {
            key: 'processCode',
            name: 'Process Code',
            fieldName: 'Title',
            minWidth: 190,
            maxWidth: 210,
            isResizable: true
        },
        {
            key: 'fileName',
            name: 'File Name',
            minWidth: 150,
            maxWidth: 260,
            isResizable: true,
            onRender: (item: ICcRow) => <span title={fileNameOf(item.FileRef0)}>{fileNameOf(item.FileRef0)}</span>
        },
        {
            key: 'currentStep',
            name: 'Current Step',
            minWidth: 170,
            maxWidth: 230,
            isResizable: true,
            onRender: (item: ICcRow) => {
                if (item.Status !== 'Processing') return <span style={{ color: '#a19f9d' }}>Completed</span>;
                const progress = ccProgress.get(item.Id);
                return <StepCell step={progress?.step} total={progress?.totalSteps} waitingFor={progress?.waitingFor} />;
            }
        },
        {
            key: 'status',
            name: 'Status',
            minWidth: 150,
            maxWidth: 170,
            onRender: (item: ICcRow) => (
                <Stack horizontal verticalAlign="center" tokens={{ childrenGap: 6 }}>
                    <span style={getStatusBadgeStyle(item.Status)}>{item.Status}</span>
                    {myTaskByProcess.has(item.Id) && <span className={styles.actionPill}>Your action</span>}
                </Stack>
            )
        },
        {
            key: 'action',
            name: 'Action',
            minWidth: 110,
            maxWidth: 130,
            onRender: (item: ICcRow) => {
                // The user's own Pending task opens for signing; otherwise any task of the document opens view-only (FIN_CC)
                const myTaskId = myTaskByProcess.get(item.Id);
                if (myTaskId) {
                    return <PrimaryButton text="Execute Task" onClick={() => window.open(taskEditUrl(myTaskId), '_blank')} styles={primaryButtonStyles} />;
                }
                const openTaskId = ccProgress.get(item.Id)?.openTaskId;
                return (
                    <PrimaryButton
                        text="View"
                        title={openTaskId ? "Open this document view-only" : "No approval task to open yet"}
                        disabled={!openTaskId}
                        onClick={() => openTaskId && window.open(taskEditUrl(openTaskId), '_blank')}
                        styles={secondaryButtonStyles}
                    />
                );
            }
        }
    ];

    const onRenderCcGroupHeader = (headerProps?: IDetailsGroupDividerProps): JSX.Element | null => {
        if (!headerProps || !headerProps.group) return null;
        const group = headerProps.group;
        const batch = group.data as ICcBatch;
        const total = batch.documents.length;
        const done = batch.documents.filter(d => d.Status !== 'Processing').length;
        const needAction = batch.documents.filter(d => myTaskByProcess.has(d.Id)).length;
        const collapsed = !!group.isCollapsed;
        const color = batchColor(batch.batchId);
        const toggle = (): void => { if (headerProps.onToggleCollapse) headerProps.onToggleCollapse(group); };

        return (
            <div
                className={styles.batchHeader}
                style={{ borderLeftColor: color.fg }}
                role="button"
                tabIndex={0}
                aria-expanded={!collapsed}
                onClick={toggle}
                onKeyDown={(e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); toggle(); } }}
            >
                <Icon iconName={collapsed ? 'ChevronRight' : 'ChevronDown'} className={styles.batchChevron} />
                <BatchChip batchId={batch.batchId} />
                <span className={styles.batchMeta}>{total} document{total === 1 ? '' : 's'}</span>
                <span className={styles.batchMeta}>Requestor: <strong>{batch.requestorName || '-'}</strong></span>
                <span className={styles.batchMeta}>Created {formatDateTime(batch.created)}</span>
                <span className={styles.batchSpacer} />
                {needAction > 0 && <span className={styles.actionPill}>{needAction} need{needAction === 1 ? 's' : ''} your action</span>}
                <span className={styles.batchProgress} title={`${done} of ${total} documents completed`}>
                    <span className={styles.progressTrack}>
                        <span className={styles.progressFill} style={{ width: `${total ? (done / total) * 100 : 0}%` }} />
                    </span>
                    {done}/{total} completed
                </span>
            </div>
        );
    };

    return (
        <section className={`${styles.esignTaskList} ${hasTeamsContext ? styles.teams : ''}`}>
            <Stack tokens={{ childrenGap: 20 }} style={{ maxWidth: '100%', margin: '0 auto', padding: '8px 0' }}>
                <div>
                    <Text variant="xLarge" style={{ fontWeight: 600, color: '#0078d4' }}>Welcome, {escape(props.userDisplayName)}</Text>
                    <Text block variant="medium" style={{ color: '#605e5c', marginTop: 5 }}>
                        Track your active requests and manage pending sign-off tasks.
                    </Text>
                </div>

                {loading && <Spinner size={SpinnerSize.large} label="Loading data..." />}

                {/* 1. My Processing Requests Section */}
                {!loading && (
                    <div style={{ marginBottom: 20 }}>
                        <SectionTitle title="My Active Requests" count={processingRequests.length} />
                        {processingRequests.length === 0 ? (
                            <MessageBar messageBarType={MessageBarType.info}>
                                No active requests found.
                            </MessageBar>
                        ) : (
                            <>
                                <SectionSearch
                                    placeholder="Search process code, file or status"
                                    value={requestSearch}
                                    onChange={value => { setRequestSearch(value); setRequestPage(1); }}
                                />
                                {filteredRequests.length === 0 ? (
                                    <MessageBar messageBarType={MessageBarType.info}>No requests match the search.</MessageBar>
                                ) : (
                                    <>
                                        <div className={styles.tableCard}>
                                            <DetailsList
                                                items={pagedRequests}
                                                columns={requestColumns}
                                                selectionMode={SelectionMode.none}
                                                layoutMode={1} // Justified: columns stretch to fill the available width
                                            />
                                        </div>
                                        <Pager page={requestPage} totalItems={filteredRequests.length} itemLabel="requests" onPageChange={setRequestPage} />
                                    </>
                                )}
                            </>
                        )}
                    </div>
                )}

                {/* 2. My Pending Tasks Section */}
                {!loading && (
                    <div style={{ marginBottom: isFinCc ? 20 : 0 }}>
                        <SectionTitle title="My Pending Tasks" count={tasks.length} />
                        {tasks.length === 0 ? (
                            <MessageBar messageBarType={MessageBarType.info}>
                                No pending tasks found for <strong>{escape(props.userDisplayName)}</strong>.
                            </MessageBar>
                        ) : (
                            <>
                                <SectionSearch
                                    placeholder="Search process code, file, requestor or task"
                                    value={taskSearch}
                                    onChange={value => { setTaskSearch(value); setTaskPage(1); }}
                                />
                                {filteredTasks.length === 0 ? (
                                    <MessageBar messageBarType={MessageBarType.info}>No tasks match the search.</MessageBar>
                                ) : (
                                    <>
                                        <div className={styles.tableCard}>
                                            <DetailsList
                                                items={pagedTasks}
                                                columns={columns}
                                                selectionMode={SelectionMode.none}
                                                layoutMode={1} // Justified: columns stretch to fill the available width
                                            />
                                        </div>
                                        <Pager page={taskPage} totalItems={filteredTasks.length} itemLabel="tasks" onPageChange={setTaskPage} />
                                    </>
                                )}
                            </>
                        )}
                    </div>
                )}

                {/* 3. Finance Batches (CC) Section: FIN_CC role only */}
                {!loading && isFinCc && (
                    <div>
                        <SectionTitle
                            title="Finance Batches (CC)"
                            count={ccBatches.length}
                            subtitle={`Active Finance batches you are copied on${ccActionTotal > 0 ? ` · ${ccActionTotal} document${ccActionTotal === 1 ? '' : 's'} need your action` : ''}.`}
                        />
                        {ccLoading && <Spinner size={SpinnerSize.medium} label="Loading Finance batches..." />}
                        {!ccLoading && ccError && <MessageBar messageBarType={MessageBarType.error}>{ccError}</MessageBar>}
                        {!ccLoading && !ccError && ccBatches.length === 0 && (
                            <MessageBar messageBarType={MessageBarType.info}>No active Finance batches.</MessageBar>
                        )}
                        {!ccLoading && !ccError && ccBatches.length > 0 && (
                            <>
                                <div className={styles.tableCard}>
                                    <DetailsList
                                        items={ccItems}
                                        groups={ccGroups}
                                        columns={ccColumns}
                                        selectionMode={SelectionMode.none}
                                        layoutMode={1} // Justified: columns stretch to fill the available width
                                        groupProps={{ onRenderHeader: onRenderCcGroupHeader, showEmptyGroups: false }}
                                    />
                                </div>
                                <Pager page={ccPage} totalItems={ccBatches.length} itemLabel="batches" onPageChange={setCcPage} />
                            </>
                        )}
                    </div>
                )}

                {/* 4. My Approval History Section */}
                {!loading && currentUserId !== null && (
                    <ApprovalHistorySection sp={esignSp} userId={currentUserId} context={props.context} />
                )}
            </Stack>
        </section>
    );
};

export default EsignTaskList;
