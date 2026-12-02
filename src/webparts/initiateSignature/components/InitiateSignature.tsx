import * as React from 'react';
import { useState, useEffect } from 'react';
import { IInitiateSignatureProps } from './IInitiateSignatureProps';
import { getSP } from '../../../common/pnpjsConfig';
import { SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/files';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import '@pnp/sp/security';
import { PermissionKind } from '@pnp/sp/security';
import PdfViewer, { ISignaturePlaceholder } from './PdfViewer';
import Sidebar, { IApprover } from './Sidebar';
import { TouchDragProvider } from './TouchDragContext';
import styles from './InitiateSignature.module.scss';
import { ApprovalService, IApprovalMapItem } from '../../../common/services/ApprovalService';
import { generatePDFHash } from '../../../common/utils/HashHelper';
import { PDFDocument, rgb } from 'pdf-lib';
import { generateQrCodeImageBytes } from '../../../common/utils/QrCodeHelper';
import { PdfUtils } from '../../../common/utils/PdfUtils';
import { IGridBox, IRemarksArea, ITextAnnotation } from '../../../common/models/IEsignState';
import { DEFAULT_GRID_BOX_CELLS, DEFAULT_GRID_BOX_TITLE, GRID_BOX_CELL_ROLES, remarksRowRatio } from '../../../common/utils/GridBoxLayout';
import { resolveRoleRow, computeCellPlaceholderRects, recomputeAnchoredPlaceholders } from './approvalBoxAutoFill';
import { WhitelistService } from '../../../common/services/WhitelistService';
import "bootstrap/dist/css/bootstrap.min.css";
import { sanitizeApproverName, getEncodedFolderUrl, generateBatchId, isFinancePath } from '../../../common/utils/helper';
import { Dialog, DialogType, DialogFooter, PrimaryButton, DefaultButton } from '@fluentui/react';
import { LIST_PROCESS, LIST_TASKS, LIST_ACTIVITY_LOG, TENANT_DOMAIN, SITES_ESIGN, SITE_REDIRECT, BATCH_ROLLBACK_NOTE } from '../../../common/constants';
import { IBatchIssue, IBatchNotice, explainSpError, readBatchFileRefs } from '../../../common/utils/BatchErrors';
import { BatchNoticeBody } from '../../../common/components/BatchNotice';
import { ConfirmDialog } from '../../../common/components/ConfirmDialog';
import { BatchDocStrip, IBatchDocTab } from './BatchDocStrip';

/** A batch notice on screen, with the actions its footer offers. */
interface IBatchNoticeState {
    notice: IBatchNotice;
    /** Documents the "Remove from batch" button takes out */
    removeRefs?: string[];
    /** Shows "Back to library" instead of continuing on this page */
    backToLibrary?: boolean;
}

/**
 * Parameters for createProcessForDocument — the reusable per-document creation routine shared by
 * the single-document save and the batch loop. When `batch` is omitted the created Approvals
 * Process item is identical to the original single-flow item (no BatchId/BatchMode). When `batch`
 * is supplied, every item in the batch shares one batchId and BatchMode='AllOrNothing'.
 * The embedding step also draws any supplied grid boxes and free texts into the PDF (in addition
 * to the optional QR code) before hashing and overwriting the SharePoint file.
 */
interface ICreateProcessParams {
    fileRef: string;
    fileBlob: Blob;
    approvers: IApprover[];
    placeholders: ISignaturePlaceholder[];
    gridBoxes: IGridBox[];
    texts: ITextAnnotation[];
    reviewerCanDownload: boolean;
    embedQrCode: boolean;
    currentUserId: number;
    spDoc: SPFI;
    spList: SPFI;
    batch?: { batchId: string; batchMode: string };
}

/** A request built in memory by prepareProcessForDocument, not yet written to SharePoint. */
interface IPreparedProcess {
    fileRef: string;
    title: string;
    /** The file as it is now in the library (used to undo the stamp if a batch stops) */
    originalBlob: Blob;
    /** Stamped PDF to upload; undefined when nothing is drawn on the document */
    stampedBlob?: Blob;
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    listProcessPayload: any;
}

/**
 * A single document being configured in batch mode. Each descriptor keeps its own approvers and
 * placeholders so every document is configured independently before the all-or-nothing submit.
 */
interface IBatchDocument {
    fileRef: string;
    fileName: string;
    blob: Blob | undefined;
    fileUrl: string | undefined;
    approvers: IApprover[];
    placeholders: ISignaturePlaceholder[];
    gridBoxes: IGridBox[];
    texts: ITextAnnotation[];
    reviewerCanDownload: boolean;
    embedQrCode: boolean;
    loaded: boolean;
    /** Why this document cannot be sent (failed to load, or already has an active request) */
    issue?: IBatchIssue;
}

const InitiateSignature: React.FC<IInitiateSignatureProps> = (props) => {
    const { context } = props;
    const [fileUrl, setFileUrl] = useState<string | null>(null);
    const [fileBlob, setFileBlob] = useState<Blob | null>(null);
    const [loading, setLoading] = useState<boolean>(false);
    const [approvers, setApprovers] = useState<IApprover[]>([]);
    const [approvalMap, setApprovalMap] = useState<IApprovalMapItem[]>([]);
    const [placeholders, setPlaceholders] = useState<ISignaturePlaceholder[]>([]);
    const [gridBoxes, setGridBoxes] = useState<IGridBox[]>([]);
    const [texts, setTexts] = useState<ITextAnnotation[]>([]);
    // Grid box or text being edited in the sidebar
    const [selectedId, setSelectedId] = useState<string | null>(null);
    const [placementMode, setPlacementMode] = useState<'current' | 'all' | 'range'>('current');
    const [numPages, setNumPages] = useState<number>(0);
    const [visiblePage, setVisiblePage] = useState<number>(1); // Page the user is looking at
    const [isSaving, setIsSaving] = useState<boolean>(false);
    const [validationTriggered, setValidationTriggered] = useState<boolean>(false);
    const [hideDialog, setHideDialog] = useState<boolean>(true);
    const [hideErrorDialog, setHideErrorDialog] = useState<boolean>(true);
    const [isPendingDialogVisible, setIsPendingDialogVisible] = useState<boolean>(false);
    const [reviewerCanDownload, setReviewerCanDownload] = useState<boolean>(true);
    const [embedQrCode, setEmbedQrCode] = useState<boolean>(true);

    // Metadata for the current file
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const [fileMetadata, setFileMetadata] = useState<any>(null);

    const queryParams = new URLSearchParams(window.location.search);
    const fileRef = queryParams.get('fileRef');
    const sourcePage = queryParams.get('source');

    // Batch mode detection (FEAT-002): the batch command redirects with a `fileRefs` query param
    // holding a URI-encoded JSON array of server-relative URLs (see FEAT-001 findings). If present
    // and it parses to an array of >=1 strings we enter batch mode; otherwise the single-file path
    // below behaves exactly as before.
    // The batch command normally stores the list in sessionStorage and passes only its key
    // (`batchKey`), so a batch has no size limit; `fileRefs` is the fallback when storage is blocked.
    const batchKeyParam = queryParams.get('batchKey');
    const batchFileRefs = React.useMemo<string[] | null>(() => {
        if (batchKeyParam) return readBatchFileRefs(batchKeyParam) || null;
        const raw = queryParams.get('fileRefs');
        if (!raw) return null;
        try {
            const parsed = JSON.parse(raw);
            if (Array.isArray(parsed) && parsed.length >= 1 && parsed.every(r => typeof r === 'string')) {
                return parsed as string[];
            }
        } catch (e) {
            console.error('[InitiateSignature] Failed to parse fileRefs query param', e);
        }
        return null;
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, []);
    const isBatchMode = !!batchFileRefs;
    // Opened with a batch key whose list is gone (link opened in another tab, or browser data cleared)
    const batchListMissing = !!batchKeyParam && !batchFileRefs;

    // CHANGE 5 (FEAT-002): the Approval Box section is Finance-only. "Finance" is a document
    // LIBRARY under /sites/DMS, so the SITE url in `source` (e.g. https://.../sites/DMS) never
    // contains "/sites/DMS/Finance". The Finance path only appears in the FILE path. So detect
    // Finance from the document's server-relative path(s): `fileRef` for the single flow and every
    // entry of `batchFileRefs` for the batch flow, matched against the configured Finance libraries
    // ("/sites/DMS/Finance" and "/sites/DMS/Corporate Finance") via the shared isFinancePath helper.
    const isFinance = React.useMemo(() => {
        const refs = isBatchMode ? (batchFileRefs || []) : (fileRef ? [fileRef] : []);
        // Treat the document as Finance when every selected document lives under a Finance
        // library. (In batch mode all documents come from the same Finance selection.)
        return refs.length > 0 && refs.every(r => isFinancePath(r || ''));
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [fileRef, isBatchMode, batchFileRefs]);

    // Per-document batch state: each document keeps its own approvers/placeholders.
    const [batchDocs, setBatchDocs] = useState<IBatchDocument[]>([]);
    const [activeDocIndex, setActiveDocIndex] = useState<number>(0);
    const [batchNotice, setBatchNotice] = useState<IBatchNoticeState | null>(null);
    // "Send signature request?" confirmation, shown after validation passes
    const [sendConfirmOpen, setSendConfirmOpen] = useState<boolean>(false);
    const [batchDialogVisible, setBatchDialogVisible] = useState<boolean>(false);
    // Documents waiting for "Remove from batch?" confirmation
    const [removeConfirmRefs, setRemoveConfirmRefs] = useState<string[] | null>(null);

    /** Folder of the batch documents in the library (where the requestor came from). */
    const libraryUrl = (): string => {
        const first = batchFileRefs && batchFileRefs[0];
        return (first && getEncodedFolderUrl(first, window.location.origin)) || sourcePage || `${TENANT_DOMAIN}/${SITE_REDIRECT}`;
    };

    /** Takes documents out of the batch (e.g. ones that failed to load); with none left, goes back to the library. */
    const removeBatchDocs = (refs: string[]): void => {
        const drop = new Set(refs);
        const remaining = batchDocs.filter(d => !drop.has(d.fileRef));
        batchDocs.forEach(d => { if (drop.has(d.fileRef) && d.fileUrl) URL.revokeObjectURL(d.fileUrl); });
        setBatchNotice(null);
        if (remaining.length === 0) {
            window.location.href = libraryUrl();
            return;
        }
        setBatchDocs(remaining);
        setActiveDocIndex(0);
    };

    // Batch link without its file list: explain instead of silently redirecting.
    useEffect(() => {
        if (!batchListMissing) return;
        setBatchNotice({
            backToLibrary: true,
            notice: {
                title: 'Batch file list not found',
                summary: 'This page was opened without the list of batch documents. This happens when the batch link is opened in a new tab or window, or after the browser data was cleared.',
                steps: [
                    'Click Back to library.',
                    'Select the files or folder again and click Request Signature (Batch).',
                    'Stay in the same browser tab until the request is sent: do not copy the link to another tab or window.'
                ]
            }
        });
    }, [batchListMissing]);

    // Single-document fetch effect. Skipped entirely in batch mode so there is zero behavior
    // change for the single flow (and so the no-fileRef redirect does not fire during a batch).
    useEffect(() => {
        if (isBatchMode || batchListMissing) {
            return;
        }
        if (!fileRef) {
            window.location.href = `${TENANT_DOMAIN}/${SITE_REDIRECT}`;
            return;
        }

        const fetchFile = async (): Promise<void> => {
            setLoading(true);
            try {
                // Use the sourcePage (from query param) if available, otherwise default to current context
                const sp: SPFI = getSP(context, sourcePage || undefined);

                // Check for pending process
                const esignSiteUrl = `${TENANT_DOMAIN}/${SITES_ESIGN}`;
                const spEsign: SPFI = getSP(context, esignSiteUrl);

                // Escape single quotes for OData filter
                const safeFileRef = (fileRef as string).replace(/'/g, "''");

                const pendingItems = await spEsign.web.lists.getByTitle(LIST_PROCESS).items.filter(`FileRef0 eq '${safeFileRef}' and Status eq 'Processing'`)();

                if (pendingItems.length > 0) {
                    setIsPendingDialogVisible(true);
                    setLoading(false);
                    return;
                }

                // 1. Get File Item to retrieve metadata (ID, ListId, etc)
                // We need to resolve the file item associated with the path
                const fileObj = sp.web.getFileByServerRelativePath(fileRef);
                const item = await fileObj.getItem();
                const itemFields = await item(); // get fields

                // Also get List Info
                // We can get list from the item parent context usually, or deduce it
                // A robust way works if we know the list name, but here we might just store what we have
                // For simplicity, we assume we can get basic info.

                // Let's get the Web URL and List Info more generically if possible
                // But for "Parameter" JSON, we need specific fields.
                const webUrl = context.pageContext.web.absoluteUrl;

                setFileMetadata({
                    baseUrl: context.pageContext.site.absoluteUrl, // or web url?
                    web: webUrl,
                    listId: "Unknown", // Would need extra call to parent list
                    folder: fileRef.substring(0, fileRef.lastIndexOf('/')),
                    listName: "Unknown",
                    fileName: fileRef.substring(fileRef.lastIndexOf('/') + 1),
                    itemId: itemFields.Id,
                    origin: window.location.origin,
                    fileRef: fileRef
                });

                // 2. Get Blob for Viewer
                const blob = await fileObj.getBlob();
                console.log("[InitiateSignature] PDF Blob Fetched Successfully:", blob.size, "bytes");
                setFileBlob(blob);
                const url = URL.createObjectURL(blob);
                setFileUrl(url);

            } catch (err) {
                console.error("Error fetching file:", err);
            } finally {
                setLoading(false);
            }
        };

        fetchFile().catch(console.error);

        return () => {
            if (fileUrl) URL.revokeObjectURL(fileUrl);
        };
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [fileRef, context, isBatchMode]);

    // Fetch Approval Map
    useEffect(() => {
        const fetchMap = async (): Promise<void> => {
            const esignSiteUrl = `${TENANT_DOMAIN}/${SITES_ESIGN}`;
            const sp = getSP(context, esignSiteUrl);
            const service = new ApprovalService(sp);
            const mapItems = await service.getApprovalMap();
            setApprovalMap(mapItems);
        };

        fetchMap().catch(console.error);
    }, [context]);

    // Batch mode: load every selected PDF once and seed per-document state. Reuses the same
    // cross-site fetch logic as the single flow (getSP against the source site + getFileByServerRelativePath).
    useEffect(() => {
        if (!isBatchMode || !batchFileRefs) {
            return;
        }

        const loadBatch = async (): Promise<void> => {
            setLoading(true);
            try {
                const sp: SPFI = getSP(context, sourcePage || undefined);
                const spEsign: SPFI = getSP(context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);

                const docs: IBatchDocument[] = await Promise.all(batchFileRefs.map(async (ref): Promise<IBatchDocument> => {
                    const fileName = ref.substring(ref.lastIndexOf('/') + 1);
                    const failed = (issue: IBatchIssue): IBatchDocument => ({
                        fileRef: ref,
                        fileName,
                        blob: undefined,
                        fileUrl: undefined,
                        approvers: [],
                        placeholders: [],
                        gridBoxes: [],
                        texts: [],
                        reviewerCanDownload: true,
                        embedQrCode: true,
                        loaded: false,
                        issue
                    });

                    // Same rule as the single flow: a document with a running request cannot get a second one
                    try {
                        const active: { Title?: string }[] = await spEsign.web.lists.getByTitle(LIST_PROCESS).items
                            .select('Title')
                            .filter(`FileRef0 eq '${ref.replace(/'/g, "''")}' and Status eq 'Processing'`)
                            .top(1)();
                        if (active.length > 0) {
                            return failed({
                                name: fileName,
                                cause: `This document already has an active signature request${active[0].Title ? ` (${active[0].Title})` : ''}.`,
                                solution: 'Remove it from this batch. To restart it, first cancel the active request with Canceled Request in the library.'
                            });
                        }
                    } catch (checkErr) {
                        console.error(`[InitiateSignature] Active request check failed for ${ref}`, checkErr);
                        const why = explainSpError(checkErr, 'request');
                        return failed({ name: fileName, cause: `Could not check whether this document already has an active request. ${why.cause}`, solution: why.solution });
                    }

                    try {
                        const fileObj = sp.web.getFileByServerRelativePath(ref);
                        const blob = await fileObj.getBlob();
                        const url = URL.createObjectURL(blob);
                        return {
                            fileRef: ref,
                            fileName,
                            blob: blob,
                            fileUrl: url,
                            approvers: [],
                            placeholders: [],
                            gridBoxes: [],
                            texts: [],
                            reviewerCanDownload: true,
                            embedQrCode: true,
                            loaded: true
                        };
                    } catch (docErr) {
                        console.error(`[InitiateSignature] Failed to load batch document ${ref}`, docErr);
                        const why = explainSpError(docErr, 'file');
                        return failed({ name: fileName, cause: why.cause, solution: why.solution });
                    }
                }));

                setBatchDocs(docs);
                setActiveDocIndex(0);

                // Tell the requestor at once which documents cannot be sent, instead of only at submit
                const withIssues = docs.filter(d => d.issue);
                if (withIssues.length === docs.length) {
                    setBatchNotice({
                        backToLibrary: true,
                        notice: {
                            title: 'No document in this batch can be sent',
                            summary: `None of the ${docs.length} selected document(s) can be used. The cause and fix are shown for each one.`,
                            issues: withIssues.map(d => d.issue as IBatchIssue),
                            steps: ['Fix the causes shown above.', 'Go back to the library, select the files again and click Request Signature (Batch).']
                        }
                    });
                } else if (withIssues.length > 0) {
                    setBatchNotice({
                        removeRefs: withIssues.map(d => d.fileRef),
                        notice: {
                            title: `${withIssues.length} of ${docs.length} documents cannot be sent`,
                            summary: 'These documents cannot be part of the batch yet. The other documents loaded normally.',
                            issues: withIssues.map(d => d.issue as IBatchIssue),
                            steps: [
                                `Click the Remove button below to continue with the other ${docs.length - withIssues.length} document(s), and send these later.`,
                                'Or fix the causes shown above, go back to the library and select the files again.'
                            ]
                        }
                    });
                }
            } catch (err) {
                console.error('[InitiateSignature] Error loading batch documents', err);
                const why = explainSpError(err, 'file');
                setBatchNotice({
                    backToLibrary: true,
                    notice: {
                        title: 'Batch documents could not be loaded',
                        summary: why.cause,
                        steps: [why.solution, 'Go back to the library, select the files again and click Request Signature (Batch).'],
                        detail: why.detail
                    }
                });
            } finally {
                setLoading(false);
            }
        };

        loadBatch().catch(console.error);

        return () => {
            // Revoke any object URLs created for the batch documents.
            setBatchDocs(prev => {
                prev.forEach(d => { if (d.fileUrl) URL.revokeObjectURL(d.fileUrl); });
                return prev;
            });
        };
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [isBatchMode, context]);

    // Batch mode: mirror the active document into the shared editing state (approvers,
    // placeholders, blob, metadata, toggles) so the existing Sidebar + PdfViewer render and
    // mutate the currently selected document without any prop changes.
    useEffect(() => {
        if (!isBatchMode) {
            return;
        }
        const doc = batchDocs[activeDocIndex];
        if (!doc) {
            return;
        }
        setApprovers(doc.approvers);
        setPlaceholders(doc.placeholders);
        setGridBoxes(doc.gridBoxes);
        setTexts(doc.texts);
        setReviewerCanDownload(doc.reviewerCanDownload);
        setEmbedQrCode(doc.embedQrCode);
        setFileBlob(doc.blob || null);
        setFileUrl(doc.fileUrl || null);
        setValidationTriggered(false);
        setFileMetadata(doc.blob ? {
            fileName: doc.fileName,
            fileRef: doc.fileRef,
            folder: doc.fileRef.substring(0, doc.fileRef.lastIndexOf('/')),
            origin: window.location.origin
        } : null);
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [isBatchMode, activeDocIndex, batchDocs.length]);

    // Batch mode: write the shared editing state back into the active document descriptor so each
    // document retains its own approvers/placeholders/toggles when the user navigates away.
    useEffect(() => {
        if (!isBatchMode) {
            return;
        }
        setBatchDocs(prev => {
            const doc = prev[activeDocIndex];
            if (!doc) return prev;
            if (doc.approvers === approvers && doc.placeholders === placeholders &&
                doc.gridBoxes === gridBoxes && doc.texts === texts &&
                doc.reviewerCanDownload === reviewerCanDownload && doc.embedQrCode === embedQrCode) {
                return prev;
            }
            const next = prev.slice();
            next[activeDocIndex] = { ...doc, approvers, placeholders, gridBoxes, texts, reviewerCanDownload, embedQrCode };
            return next;
        });
        // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [approvers, placeholders, gridBoxes, texts, reviewerCanDownload, embedQrCode]);

    // TEMPORARY
    useEffect(() => {
        console.log("TOTAL PDF PAGES:", numPages);
    }, [numPages]);

    useEffect(() => {
        console.log("NUMPAGES STATE:", numPages);
    }, [numPages]);

        const handleSignatureDrop = (
            page: number,
            x: number,
            y: number,
            approverId: number,
            type: 'initial' | 'signature',
            checklistName: boolean,
            checklistDate: boolean,
            checklistBadge: boolean,
            widthPercent?: number,
            heightPercent?: number
        ): void => {

            const approver = approvers.find(
                a => a.id === approverId
            );

            // ALL PAGES
            if (approver?.placementMode === 'all') {

            const groupId =
                `${Date.now()}-${approverId}-${type}`;

            const newPlaceholders: ISignaturePlaceholder[] = [];

            for (let p = 1; p <= numPages; p++) {

                newPlaceholders.push({
                    id: `${Date.now()}-${p}-${Math.random()}`,
                    groupId: groupId,
                    page: p,
                    x,
                    y,
                    approverId,
                    checklistName,
                    checklistDate,
                    checklistBadge,
                    type,
                    width: widthPercent || 20,
                    height: heightPercent || 15
                });
            }

            setPlaceholders(prev => [
                ...prev,
                ...newPlaceholders
            ]);

            return;
        }

            // PAGE RANGE
            if (approver?.placementMode === 'range') {

                const fromPage =
                    approver.rangeFromPage || 1;

                const toPage =
                    approver.rangeToPage || 1;

                if (fromPage > toPage) {

                    alert(
                        'From Page cannot be greater than To Page'
                    );

                    return;
                }

                if (toPage > numPages) {

                    alert(
                        `This PDF only has ${numPages} pages`
                    );

                    return;
                }

                const groupId =
                    `${Date.now()}-${approverId}-${type}`;

                const newPlaceholders: ISignaturePlaceholder[] = [];

                for (
                    let p = fromPage;
                    p <= toPage;
                    p++
                ) {

                    newPlaceholders.push({
                        id: `${Date.now()}-${p}-${Math.random()}`,
                        groupId: groupId,
                        page: p,
                        x,
                        y,
                        approverId,
                        checklistName,
                        checklistDate,
                        checklistBadge,
                        type,
                        width: widthPercent || 20,
                        height: heightPercent || 15
                    });
                }

                setPlaceholders(prev => [
                    ...prev,
                    ...newPlaceholders
                ]);

                return;
            }

            // SELECTED PAGES
            if (approver?.placementMode === 'selected') {

                const pages =
                    approver.selectedPages || [];

                if (pages.length === 0) {

                    alert(
                        'Please select at least one page'
                    );

                    return;
                }

                const groupId =
                    `${Date.now()}-${approverId}-${type}`;

                const newPlaceholders: ISignaturePlaceholder[] = [];

                pages.forEach(p => {

                    newPlaceholders.push({

                        id:
                            `${Date.now()}-${p}-${Math.random()}`,

                        groupId,

                        page: p,

                        x,
                        y,

                        approverId,

                        checklistName,
                        checklistDate,
                        checklistBadge,

                        type,

                        width:
                            widthPercent || 20,

                        height:
                            heightPercent || 15
                    });

                });

                setPlaceholders(prev => [
                    ...prev,
                    ...newPlaceholders
                ]);

                return;
            }

            // CURRENT PAGE
            const newPlaceholder: ISignaturePlaceholder = {
                id: Date.now().toString() + Math.random().toString(),
                page,
                x,
                y,
                approverId,
                checklistName,
                checklistDate,
                checklistBadge,
                type,
                width: widthPercent || 20,
                height: heightPercent || 15
            };

            setPlaceholders([
                ...placeholders,
                newPlaceholder
            ]);
        };

            const placeAtCenter = (
        approver: IApprover,
        type: 'initial' | 'signature',
    ): void => {
        // "Current Page" mode uses the page on screen; other modes ignore this value
        const targetPage = Math.min(Math.max(visiblePage, 1), numPages || 1);
        handleSignatureDrop(
            targetPage, 50, 50,
            approver.id,
            type,
            approver.includeName,
            approver.includeDate,
            approver.includeBadge,
            25,    // ← width (%): wider
            10,    // ← height (%): shorter → makes a horizontal rectangle
        );
    };
        const updatePlaceholder = (
            id: string,
            updates: Partial<ISignaturePlaceholder>
        ): void => {

            setPlaceholders(prev => {

                const target = prev.find(p => p.id === id);

                if (!target) {
                    return prev;
                }

                if (target.groupId) {

                    return prev.map(p => {

                        if (p.groupId !== target.groupId) {
                            return p;
                        }

                        return {
                            ...p,
                            x: updates.x !== undefined
                                ? updates.x
                                : p.x,
                            y: updates.y !== undefined
                                ? updates.y
                                : p.y,
                            width: updates.width !== undefined
                                ? updates.width
                                : p.width,
                            height: updates.height !== undefined
                                ? updates.height
                                : p.height
                        };
                    });
                }

                return prev.map(p =>
                    p.id === id
                        ? {
                            ...p,
                            ...updates
                        }
                        : p
                );
            });
        };

    // Page in view, used to place new grid boxes and texts
    const getTargetPage = (): number => Math.min(Math.max(visiblePage, 1), numPages || 1);

    // Optional grid box: added on the page in view, burned into the PDF on Process Workflow
    const addGridBox = (): void => {
        // CHANGE 5 (FEAT-002): grid boxes are Finance-only; never add one for a non-Finance document.
        if (!isFinance) return;
        const id = `grid-${Date.now()}-${Math.random()}`;
        const width = 32;
        const height = 25;

        setGridBoxes(prev => [
            ...prev,
            {
                id,
                page: getTargetPage(),
                x: (100 - width) / 2,
                y: (100 - height) / 2,
                width,
                height,
                rows: 2,
                cols: 2,
                title: DEFAULT_GRID_BOX_TITLE,
                fillIns: ['', '', ''],
                cells: DEFAULT_GRID_BOX_CELLS.map(c => ({ ...c }))
            }
        ]);
        setSelectedId(id);
    };

    // One-click Finance action: create the same 2x2 approval box as addGridBox AND auto-fill each
    // cell with its predefined approvers (an "initial" on the left and a "signature" in the center),
    // resolved from the Approval Map by the Role codes in GRID_BOX_CELL_ROLES. Each auto-filled
    // approver/placeholder stays individually removable via the existing remove controls.
    const addApprovalBoxAutoFill = async (): Promise<void> => {
        // Finance-only, same gate as addGridBox.
        if (!isFinance) return;

        const id = `grid-${Date.now()}-${Math.random()}`;
        const width = 32;
        // Taller than the plain box by the remarks row, so the cells keep the same size
        const height = Math.round(25 / (1 - remarksRowRatio(2)));
        const box: IGridBox = {
            id,
            page: getTargetPage(),
            x: (100 - width) / 2,
            y: (100 - height) / 2,
            width,
            height,
            rows: 2,
            cols: 2,
            title: DEFAULT_GRID_BOX_TITLE,
            fillIns: ['', '', ''],
            cells: DEFAULT_GRID_BOX_CELLS.map(c => ({ ...c })),
            remarks: true
        };

        const newApprovers: IApprover[] = [];
        const newPlaceholders: ISignaturePlaceholder[] = [];

        // Resolve a role slot into an IApprover (impure: awaits the whitelist badge lookup). Returns
        // undefined when no Approval Map row carries the code. Each lookup has its own try/catch so
        // one bad whitelist read never discards the other slots.
        const resolveSlotApprover = async (role: string): Promise<IApprover | undefined> => {
            const row = resolveRoleRow(role, approvalMap);
            if (!row) return undefined;

            let badgeNumber = "";
            try {
                const sp = getSP(context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);
                const whitelistItem = await WhitelistService.getWhitelistItem(sp, row.Approver.EMail);
                badgeNumber = whitelistItem?.BadgeNumber || "";
            } catch (error) {
                console.warn(`Badge lookup failed for role "${role}"; continuing without badge.`, error);
                badgeNumber = "";
            }

            return {
                id: row.Approver.Id,
                displayName: row.Approver.Title,
                email: row.Approver.EMail,
                jobTitle: row.Title,
                badgeNumber,
                includeName: false,
                includeDate: false,
                includeBadge: false,
                placementMode: 'current',
                rangeFromPage: 1,
                rangeToPage: 1,
                selectedPages: []
            };
        };

        // Append an approver, deduping by id across the batch and the current approvers state. The
        // placeholder is always created and linked to that id, even when the approver already exists.
        const addSlot = (approver: IApprover, type: 'initial' | 'signature', rect: { x: number; y: number; width: number; height: number }, cellIndex: number): void => {
            const alreadyPresent = approvers.some(a => a.id === approver.id) || newApprovers.some(a => a.id === approver.id);
            if (!alreadyPresent) {
                newApprovers.push(approver);
            }
            newPlaceholders.push({
                id: `${Date.now()}-${type}-${Math.random()}`,
                page: box.page,
                x: rect.x,
                y: rect.y,
                approverId: approver.id,
                checklistName: approver.includeName,
                checklistDate: approver.includeDate,
                checklistBadge: approver.includeBadge,
                type,
                width: rect.width,
                height: rect.height,
                gridBoxId: box.id,      // anchor to the box just created
                cellIndex,              // the loop's cell index (0..GRID_BOX_CELL_ROLES.length-1)
                anchorSlot: type        // 'initial' | 'signature' -> which cell rect
            });
        };

        // Build approvers/placeholders in the required signing order: for each cell 0->3, initial
        // before signature. Skipped slots (no matching role) simply contribute nothing.
        for (let cellIndex = 0; cellIndex < GRID_BOX_CELL_ROLES.length; cellIndex++) {
            const roles = GRID_BOX_CELL_ROLES[cellIndex];
            const rects = computeCellPlaceholderRects(box, cellIndex);

            if (roles.initialRole) {
                const initApprover = await resolveSlotApprover(roles.initialRole);
                if (initApprover) addSlot(initApprover, 'initial', rects.initialRect, cellIndex);
            }

            const signApprover = await resolveSlotApprover(roles.signatureRole);
            if (signApprover) addSlot(signApprover, 'signature', rects.signatureRect, cellIndex);
        }

        setGridBoxes(prev => [...prev, box]);
        setApprovers(prev => [...prev, ...newApprovers]);
        setPlaceholders(prev => [...prev, ...newPlaceholders]);
        setSelectedId(box.id);
    };

    const updateGridBox = (id: string, updates: Partial<IGridBox>): void => {
        setGridBoxes(prevBoxes => {
            const nextBoxes = prevBoxes.map(b => b.id === id ? { ...b, ...updates } : b);
            const nextBox = nextBoxes.find(b => b.id === id);
            if (nextBox) {
                // Keep anchored (auto-fill) placeholders synced to the box on move/resize/reshape.
                setPlaceholders(prev => recomputeAnchoredPlaceholders(nextBox, prev));
            }
            return nextBoxes;
        });
    };

    const removeGridBox = (id: string): void => {
        setGridBoxes(prev => prev.filter(b => b.id !== id));
        // Cascade: drop placeholders anchored to this box. Manual placeholders have no gridBoxId.
        setPlaceholders(prev => prev.filter(p => p.gridBoxId !== id));
        if (selectedId === id) setSelectedId(null);
    };

    // Optional free text: added on the page in view, burned into the PDF on Process Workflow
    const addText = (): void => {
        const id = `text-${Date.now()}-${Math.random()}`;

        setTexts(prev => [
            ...prev,
            {
                id,
                page: getTargetPage(),
                x: 40,
                y: 45,
                text: '',
                color: '#000000',
                size: 2 // % of page width (~12pt on A4 portrait)
            }
        ]);
        setSelectedId(id);
    };

    const updateText = (id: string, updates: Partial<ITextAnnotation>): void => {
        setTexts(prev => prev.map(t => t.id === id ? { ...t, ...updates } : t));
    };

    const removeText = (id: string): void => {
        setTexts(prev => prev.filter(t => t.id !== id));
        if (selectedId === id) setSelectedId(null);
    };

    const removePlaceholder = (id: string): void => {
        setPlaceholders(placeholders.filter(p => p.id !== id));
    };

    const clearApproverPlaceholders = (
        approverId: number
    ): void => {

        setPlaceholders(
            placeholders.filter(
                p => p.approverId !== approverId
            )
        );
    };

    const handleRemoveApprover = (id: number): void => {
        setApprovers(approvers.filter(a => a.id !== id));
        setPlaceholders(placeholders.filter(p => p.approverId !== id));
    };

    // Reusable per-document creation routine shared by the single-flow save and the batch loop.
    // When `params.batch` is undefined the LIST_PROCESS payload is byte-for-byte identical to the
    // original single-document save; when provided it ALSO stamps BatchId/BatchMode on the item.
    /**
     * Builds everything a request needs without writing to SharePoint: the stamped PDF (approval box,
     * texts, QR code), its hash and the Approvals Process payload. A batch prepares every document
     * first, so a broken PDF stops the batch before anything is written.
     */
    const prepareProcessForDocument = async (params: ICreateProcessParams): Promise<IPreparedProcess> => {
        const { fileRef: docFileRef, fileBlob: docBlob, approvers: docApprovers, placeholders: docPlaceholders, gridBoxes: docGridBoxes, texts: docTexts, reviewerCanDownload: docReviewerCanDownload, embedQrCode: docEmbedQrCode, currentUserId, batch } = params;
        let stampedBlob: Blob | undefined;

        // Generate Title ESIN-ddmmyy
        const now = new Date();
        const day = String(now.getDate()).padStart(2, '0');
        const month = String(now.getMonth() + 1).padStart(2, '0');
        const year = String(now.getFullYear()).slice(-2);
        const hours = String(now.getHours()).padStart(2, '0');
        const minutes = String(now.getMinutes()).padStart(2, '0');
        const seconds = String(now.getSeconds()).padStart(2, '0');
        const randomSuffix = Math.random().toString(36).substring(2, 5).toUpperCase();
        const esinTitle = `REQ-ESIGN-${day}${month}${year}${hours}${minutes}${seconds}${randomSuffix}`;

        // Embed Grid Boxes, Texts & Barcode Logic Start
        let finalBlobToHash = docBlob;
        // Where approvers' remarks are printed (approval box with a remarks row); saved in ProcessData
        let remarksArea: IRemarksArea | undefined;
        const docTextsToDraw = docTexts.filter(t => t.text.trim());
        if (docEmbedQrCode || docGridBoxes.length > 0 || docTextsToDraw.length > 0) {
            try {
                // 1. Load PDF
                const arrayBuffer = await docBlob.arrayBuffer();
                const pdfDoc = await PDFDocument.load(arrayBuffer);

                // 2. Draw optional grid boxes and free texts (no-ops when arrays are empty)
                await PdfUtils.drawGridBoxes(pdfDoc, docGridBoxes);
                remarksArea = PdfUtils.getRemarksArea(pdfDoc, docGridBoxes);
                await PdfUtils.drawFreeTexts(pdfDoc, docTextsToDraw);

                if (docEmbedQrCode) {
                    const qrContent = `${TENANT_DOMAIN}/${SITE_REDIRECT}/SitePages/Document-Tracker.aspx?code=${esinTitle}`;
                    const qrImageBytes = await generateQrCodeImageBytes(qrContent);
                    const pngImage = await pdfDoc.embedPng(qrImageBytes);

                    // 3. Draw on the last page bottom-right, sized as 12% of the smaller page dimension
                    const pages = pdfDoc.getPages();

                    if (pages.length > 0) {
                        const lastPage = pages[pages.length - 1];
                        const { width: pageWidth, height: pageHeight } = lastPage.getSize();

                        // Determine if page is portrait or landscape
                        const isPortrait = pageHeight > pageWidth;
                        // Size: 14% for portrait, 16% for landscape
                        const sizeFactor = isPortrait ? 0.12 : 0.16;

                        const qrSize = Math.min(pageWidth, pageHeight) * sizeFactor;
                        const padding = 2;

                        // Position bottom-right with a margin
                        const marginX = 15;
                        const marginY = 15;
                        const qrX = pageWidth - qrSize - marginX;
                        const qrY = marginY;

                        // Draw white background rectangle behind QR code
                        lastPage.drawRectangle({
                            x: qrX - padding,
                            y: qrY - padding,
                            width: qrSize + padding * 2,
                            height: qrSize + padding * 2,
                            color: rgb(1, 1, 1),
                            borderWidth: 0,
                        });
                        // Draw QR code on top
                        lastPage.drawImage(pngImage, {
                            x: qrX,
                            y: qrY,
                            width: qrSize,
                            height: qrSize,
                        });
                    }
                } // end if embedQrCode

                // 4. Save in memory; the SharePoint file is overwritten later by uploadPreparedFile
                const modifiedPdfBytes = await pdfDoc.save();
                finalBlobToHash = new Blob([modifiedPdfBytes as unknown as BlobPart], { type: 'application/pdf' });
                stampedBlob = finalBlobToHash;

            } catch (embedError) {
                console.error("Failed to embed grid boxes / texts / QR code", embedError);
                throw embedError; // Rethrow to halt the actual processing and show normal error log
            }
        }
        // Embed Grid Boxes, Texts & Barcode Logic End

        // Generate Hash from modified (or original) PDF
        const hashHex = await generatePDFHash(finalBlobToHash);

        // Construct ProcessSignature
        const processSignature = docApprovers.map(approver => {
            const appPlaceholders = docPlaceholders.filter(p => p.approverId === approver.id);

            const placeholderPayload = appPlaceholders.map(p => ({
                PageNo: p.page,
                Left: p.x,
                Top: p.y,
                Width: p.width,
                Height: p.height,
                PlaceType: p.type === 'initial' ? 2 : 1,
                displayName: sanitizeApproverName(approver.displayName),
                BadgeNumber: approver.badgeNumber || "",
                ChecklistDate: p.checklistDate.toString(),
                CheckListName: p.checklistName.toString(),
                CheckListBadge: (p.checklistBadge || false).toString()
            }));

            const mapItem = approvalMap.find(m => m.Approver.Id === approver.id);
            const authorizedApprovers = mapItem ? mapItem.AuthorizedApprovers : "";
            const secretaries = mapItem ? mapItem.Secretaries : "";

            // Approval-box cell of the approver (its signature slot first), printed in front of their remark
            const anchored = appPlaceholders
                .filter(p => p.gridBoxId !== undefined && p.cellIndex !== undefined)
                .sort((a, b) => (a.type === 'signature' ? 0 : 1) - (b.type === 'signature' ? 0 : 1))[0];
            const anchorBox = anchored ? docGridBoxes.find(b => b.id === anchored.gridBoxId) : undefined;
            const anchorCell = anchorBox && anchored ? anchorBox.cells[anchored.cellIndex as number] : undefined;

            return {
                userId: approver.id,
                displayNameApprover: approver.displayName,
                emailApprover: approver.email,
                badgeNumberApprover: approver.badgeNumber || "",
                authorizedApprovers: authorizedApprovers,
                secretaries: secretaries,
                Placeholder: placeholderPayload,
                RemarksLabel: anchorCell ? anchorCell.footer.trim() || undefined : undefined
            };
        });

        // Title is already generated above
        // Construct Full JSON
        const payload = {
            title: esinTitle,
            requestor: {
                email: context.pageContext.user.email,
                displayName: context.pageContext.user.displayName,
            },
            hashHex: hashHex,
            fileRef: docFileRef,
            status: "Processing",
            ProcessSignature: processSignature,
            RemarksArea: remarksArea
        };

        const jsonString = JSON.stringify(payload);
        const emailString = docApprovers.map(a => a.email).join(';');

        // Build the LIST_PROCESS add payload. Keep this byte-for-byte identical to the original
        // single-document save; only stamp BatchId/BatchMode when running as part of a batch.
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const listProcessPayload: any = {
            Title: payload.title,
            HashHex: payload.hashHex,
            FileRef0: payload.fileRef,
            RequestorId: currentUserId,
            Status: payload.status,
            ProcessData: jsonString,
            UserNotif: emailString,
            isDownloadable: docReviewerCanDownload.toString()
        };
        if (batch) {
            listProcessPayload.BatchId = batch.batchId;
            listProcessPayload.BatchMode = batch.batchMode;
        }

        return { fileRef: docFileRef, title: payload.title, originalBlob: docBlob, stampedBlob, listProcessPayload };
    };

    /** Overwrites the SharePoint file with the stamped PDF (no-op when nothing was stamped). */
    const uploadPreparedFile = async (prepared: IPreparedProcess, spDoc: SPFI): Promise<void> => {
        if (!prepared.stampedBlob) return;
        // In @pnp/sp, setContentChunked usually takes a Blob or Stream
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        await spDoc.web.getFileByServerRelativePath(prepared.fileRef).setContentChunked(prepared.stampedBlob as any, {
            progress: (data) => console.log("Upload progress:", data.stage, data.offset)
        });
    };

    /** Creates the Approvals Process item (this starts the Power Automate flow); returns its ID. */
    const addPreparedProcess = async (prepared: IPreparedProcess, spList: SPFI): Promise<number> => {
        let added;
        try {
            added = await spList.web.lists.getByTitle(LIST_PROCESS).items.add(prepared.listProcessPayload);
        } catch (addErr) {
            // "Invalid text value": a value is longer than a single-line text column allows (255 characters)
            const message = addErr instanceof Error ? addErr.message : String(addErr);
            if (message.indexOf('Invalid text value') !== -1) {
                const tooLong = Object.keys(prepared.listProcessPayload)
                    .filter(key => key !== 'ProcessData' && typeof prepared.listProcessPayload[key] === 'string' && prepared.listProcessPayload[key].length > 255)
                    .map(key => `${key} (${prepared.listProcessPayload[key].length} characters)`);
                if (tooLong.length > 0) {
                    console.error("Approvals Process values longer than 255 characters:", tooLong, prepared.listProcessPayload);
                    throw new Error(`The request could not be saved: ${tooLong.join(', ')} exceeds 255 characters. Ask the administrator to change this Approvals Process column to "Multiple lines of text".`);
                }
            }
            throw addErr;
        }
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const data = (added && (added as any).data) || added;
        return data && typeof data.Id === 'number' ? data.Id : 0;
    };

    const addPreparedActivity = async (prepared: IPreparedProcess, spList: SPFI, currentUserId: number): Promise<void> => {
        await spList.web.lists.getByTitle(LIST_ACTIVITY_LOG).items.add({
            Activity: "Initiated Signature Request",
            UserIdId: currentUserId,
            ProcessTitle: prepared.title
        });
    };

    /** Single flow: prepare the document in memory, then write it (file, Process item, Activity Log). */
    const createProcessForDocument = async (params: ICreateProcessParams): Promise<void> => {
        const prepared = await prepareProcessForDocument(params);
        await uploadPreparedFile(prepared, params.spDoc);
        await addPreparedProcess(prepared, params.spList);
        await addPreparedActivity(prepared, params.spList, params.currentUserId);
    };

    /** @param confirmed true once the requestor confirmed in the "Send signature request?" dialog */
    const handleSaveWorkflow = async (confirmed: boolean = false): Promise<void> => {
        if (!fileMetadata || !fileBlob) return;

        // Validation: Check if all approvers have at least one box
        let hasMissing = false;
        for (const approver of approvers) {
            const hasBox = placeholders.some(p => p.approverId === approver.id);
            if (!hasBox) {
                hasMissing = true;
            }
        }

        if (hasMissing) {
            setValidationTriggered(true);
            setHideErrorDialog(false);
            // alert("Box Specimen approver ada yang belum di tambahkan");
            return;
        }

        // Clear validation if passed
        setValidationTriggered(false);
        if (!confirmed) {
            setSendConfirmOpen(true);
            return;
        }
        setIsSaving(true);

        try {
            const sourceUrl = new URLSearchParams(window.location.search).get('source') || context.pageContext.web.absoluteUrl;
            const esignSiteUrl = `${TENANT_DOMAIN}/${SITES_ESIGN}`;

            // SP for document operations (source site where the file lives)
            const spDoc: SPFI = getSP(context, sourceUrl);
            // SP for list operations (eSign site where LIST_PROCESS and LIST_ACTIVITY_LOG live)
            const spList: SPFI = getSP(context, esignSiteUrl);

            // Fetch Current User to get ID (resolved once, passed into the helper)
            const currentUser = await spList.web.currentUser();

            // Single flow: call the shared helper with `batch` undefined so the LIST_PROCESS
            // payload stays byte-for-byte identical (no BatchId/BatchMode written). The
            // component-level grid boxes/texts are threaded in so the helper embeds them exactly
            // as the standalone GridBox flow did.
            await createProcessForDocument({
                fileRef: fileMetadata.fileRef,
                fileBlob: fileBlob,
                approvers: approvers,
                placeholders: placeholders,
                gridBoxes: gridBoxes,
                texts: texts,
                reviewerCanDownload: reviewerCanDownload,
                embedQrCode: embedQrCode,
                currentUserId: currentUser.Id,
                spDoc: spDoc,
                spList: spList
            });

            // alert("Workflow processing initiated successfully!");
            setHideDialog(false);

            /* Redirect moved to Dialog Dismiss/Action
            if (fileMetadata && fileMetadata.folder) {
                window.location.href = window.location.origin + fileMetadata.folder;
            }
            */

        } catch (err) {
            console.error("Error processing workflow:", err);
            const detail = err instanceof Error && err.message.indexOf('exceeds 255 characters') !== -1 ? `\n\n${err.message}` : '';
            alert(`Error processing workflow. Check console.${detail}`);
        } finally {
            setIsSaving(false);
        }
    };

    // Batch submit (FEAT-002): validate every document, then create one Approvals Process item per
    // document, all sharing one BatchId with BatchMode='AllOrNothing'. The existing Power Automate
    // flow triggers on item-created in LIST_PROCESS, so each created item fires its own initiate
    // email automatically — no email code is added here.
    /**
     * Read-only check that a batch document can be sent right now: no active request on it, not
     * checked out, and the requestor may edit it (the approval box and QR code are drawn into the file).
     */
    const checkBatchDocument = async (doc: IBatchDocument, spDoc: SPFI, spList: SPFI): Promise<IBatchIssue | undefined> => {
        const name = doc.fileName;
        try {
            const active: { Title?: string }[] = await spList.web.lists.getByTitle(LIST_PROCESS).items
                .select('Title')
                .filter(`FileRef0 eq '${doc.fileRef.replace(/'/g, "''")}' and Status eq 'Processing'`)
                .top(1)();
            if (active.length > 0) {
                return {
                    name,
                    cause: `This document already has an active signature request${active[0].Title ? ` (${active[0].Title})` : ''}. It may have been sent from another tab or by someone else.`,
                    solution: 'Remove it from this batch, or first cancel the active request with Canceled Request in the library.'
                };
            }

            const file = spDoc.web.getFileByServerRelativePath(doc.fileRef);
            const info: { CheckOutType?: number } = await file.select('CheckOutType')();
            if (info.CheckOutType !== undefined && info.CheckOutType !== 2) { // 2 = not checked out
                let who = '';
                try {
                    const byUser: { CheckedOutByUser?: { Title?: string } } = await file.select('CheckedOutByUser/Title').expand('CheckedOutByUser')();
                    who = byUser.CheckedOutByUser?.Title || '';
                } catch { /* the name is optional */ }
                return {
                    name,
                    cause: `The file is checked out${who ? ` by ${who}` : ''}, so the approval box and QR code cannot be added to it.`,
                    solution: `Check the file in${who ? `, or ask ${who} to check it in` : ''}, then click Process Workflow again.`
                };
            }

            try {
                const item = await file.getItem();
                if (!(await item.currentUserHasPermissions(PermissionKind.EditListItems))) {
                    return {
                        name,
                        cause: 'You do not have permission to edit this file, so the approval box and QR code cannot be added to it.',
                        solution: 'Ask the library owner for edit access to the file, or remove it from this batch.'
                    };
                }
            } catch (permErr) {
                console.warn(`[InitiateSignature] Permission check skipped for ${doc.fileRef}`, permErr);
            }
            return undefined;
        } catch (err) {
            console.error(`[InitiateSignature] Batch check failed for ${doc.fileRef}`, err);
            const why = explainSpError(err, 'file');
            return { name, cause: why.cause, solution: why.solution };
        }
    };

    /** Cancels any Pending task of the given processes (best effort; failures are only logged). */
    const cancelRollbackTasks = async (processIds: number[], spList: SPFI): Promise<void> => {
        if (processIds.length === 0) return;
        try {
            const filter = `(${processIds.map(id => `ProcessID/Id eq ${id}`).join(' or ')}) and Status eq 'Pending'`;
            const tasks: { Id: number }[] = await spList.web.lists.getByTitle(LIST_TASKS).items.select('Id').filter(filter).top(5000)();
            for (const t of tasks) {
                try {
                    await spList.web.lists.getByTitle(LIST_TASKS).items.getById(t.Id).update({ Status: 'Canceled', Comments: BATCH_ROLLBACK_NOTE });
                } catch (taskErr) {
                    console.warn(`[InitiateSignature] Could not cancel rollback task ${t.Id}`, taskErr);
                }
            }
        } catch (err) {
            console.warn('[InitiateSignature] Could not read rollback tasks', err);
        }
    };

    /**
     * Writes a checked batch: uploads every stamped file, then creates every Process item, then the
     * Activity Log entries. If an upload or item fails, what was written is undone (files restored,
     * created requests canceled) so no document is left half-sent. Returns a notice on failure.
     */
    const commitBatch = async (prepared: IPreparedProcess[], docs: IBatchDocument[], spDoc: SPFI, spList: SPFI, currentUserId: number): Promise<IBatchNotice | undefined> => {
        const nameOf = (p: IPreparedProcess): string => (docs.find(d => d.fileRef === p.fileRef) || { fileName: p.fileRef }).fileName;
        const uploaded: IPreparedProcess[] = [];

        /** Puts the original content back into every stamped file; returns the names that failed. */
        const restoreFiles = async (): Promise<string[]> => {
            const failed: string[] = [];
            for (const p of uploaded) {
                try {
                    // eslint-disable-next-line @typescript-eslint/no-explicit-any
                    await spDoc.web.getFileByServerRelativePath(p.fileRef).setContentChunked(p.originalBlob as any, {});
                } catch (restoreErr) {
                    console.error(`[InitiateSignature] Could not restore ${p.fileRef}`, restoreErr);
                    failed.push(nameOf(p));
                }
            }
            return failed;
        };
        const restoreNote = (failed: string[]): string => uploaded.length === 0
            ? ''
            : failed.length === 0
                ? ` The ${uploaded.length} file(s) already stamped were restored to their original content.`
                : ` ${failed.length} file(s) could not be restored and still carry the approval box or QR code: ${failed.join(', ')}. Restore them from the file's Version History in the library.`;

        // a) Stamped files (no request exists yet, so restoring the files undoes everything)
        for (const p of prepared) {
            try {
                await uploadPreparedFile(p, spDoc);
                if (p.stampedBlob) uploaded.push(p);
            } catch (uploadErr) {
                console.error(`[InitiateSignature] Upload failed for ${p.fileRef}`, uploadErr);
                const why = explainSpError(uploadErr, 'file');
                const failedRestore = await restoreFiles();
                return {
                    title: 'Batch not sent',
                    summary: `Nothing was sent: "${nameOf(p)}" could not be saved.${restoreNote(failedRestore)}`,
                    issues: [{ name: nameOf(p), cause: why.cause, solution: why.solution }],
                    steps: ['Fix the cause shown above.', 'Click Process Workflow again.'],
                    detail: why.detail
                };
            }
        }

        // b) Process items (each starts the approval flow); on failure cancel the ones already created
        const created: { id: number; name: string }[] = [];
        for (const p of prepared) {
            try {
                created.push({ id: await addPreparedProcess(p, spList), name: nameOf(p) });
            } catch (addErr) {
                console.error(`[InitiateSignature] Creating the request failed for ${p.fileRef}`, addErr);
                const why = explainSpError(addErr, 'request');
                // The Notes marker tells the Initiate flow this is a system rollback (see BATCH_ROLLBACK_NOTE)
                const notCanceled: string[] = [];
                for (const c of created) {
                    const item = spList.web.lists.getByTitle(LIST_PROCESS).items.getById(c.id);
                    try {
                        await item.update({ Status: 'Canceled', Notes: BATCH_ROLLBACK_NOTE });
                    } catch {
                        try { await item.update({ Status: 'Canceled' }); } catch { notCanceled.push(c.name); }
                    }
                }
                // The flow may already have created a first task; cancel it so it does not stay Pending
                await cancelRollbackTasks(created.map(c => c.id), spList);
                const failedRestore = await restoreFiles();
                return {
                    title: 'Batch not sent',
                    summary: `The request for "${nameOf(p)}" could not be created, so the whole batch was stopped.` +
                        (created.length > 0
                            ? ` The ${created.length - notCanceled.length} request(s) created just before were canceled at once, so nobody can sign them.`
                            : '') +
                        (notCanceled.length > 0 ? ` These could not be canceled: ${notCanceled.join(', ')}. Cancel them with Canceled Request in the library.` : '') +
                        restoreNote(failedRestore),
                    issues: [{ name: nameOf(p), cause: why.cause, solution: why.solution }],
                    steps: ['Fix the cause shown above.', 'Click Process Workflow again.'],
                    detail: why.detail
                };
            }
        }

        // c) Activity Log: the requests already exist, so a failure here is only logged
        for (const p of prepared) {
            try {
                await addPreparedActivity(p, spList, currentUserId);
            } catch (logErr) {
                console.warn(`[InitiateSignature] Activity Log entry failed for ${p.fileRef}`, logErr);
            }
        }
        return undefined;
    };

    /**
     * Takes a document out of the batch before sending: it gets no request and its file is not touched (stamps are only
     * written on send). The live edits of the active document are kept; at least one document stays.
     */
    const removeBatchDoc = (index: number): void => {
        const doc = batchDocs[index];
        if (!doc || isSaving || batchDocs.length <= 1) return;
        if (!confirm(`Remove "${doc.fileName}" from this batch?\n\nNo signature request will be sent for it, and the file itself is not changed.`)) return;

        const nextActive = index < activeDocIndex ? activeDocIndex - 1 : Math.min(activeDocIndex, batchDocs.length - 2);
        setBatchDocs(prev => {
            const removed = prev[index];
            if (removed && removed.fileUrl) URL.revokeObjectURL(removed.fileUrl);
            return prev
                .map((d, i) => i === activeDocIndex ? { ...d, approvers, placeholders, gridBoxes, texts, reviewerCanDownload, embedQrCode } : d)
                .filter((_, i) => i !== index);
        });
        setActiveDocIndex(nextActive);
        setBatchNotice(null); // a notice may point at a document number that has just shifted
    };

    /** @param confirmed true once the requestor confirmed in the "Send signature request?" dialog */
    const handleBatchSubmit = async (confirmed: boolean = false): Promise<void> => {
        // Compose the authoritative document list by folding the live editing state into the active
        // document (the write-back effect is async and may not have flushed the latest keystroke).
        const docs = batchDocs.map((d, i) => i === activeDocIndex
            ? { ...d, approvers, placeholders, gridBoxes, texts, reviewerCanDownload, embedQrCode }
            : d);

        // Validation: every document must have loaded, have >=1 approver, and every approver in a
        // document must have >=1 placeholder box (same rule the single flow enforces).
        const incomplete = (summary: string, steps: string[]): void => setBatchNotice({ notice: { title: 'Batch incomplete', summary, steps } });

        for (let i = 0; i < docs.length; i++) {
            const doc = docs[i];
            if (!doc.loaded || !doc.blob) {
                setActiveDocIndex(i);
                setBatchNotice({
                    removeRefs: docs.length > 1 ? [doc.fileRef] : undefined,
                    notice: {
                        title: 'Batch incomplete',
                        summary: `Document ${i + 1} cannot be sent, so the batch was not sent.`,
                        issues: [doc.issue || { name: doc.fileName, cause: 'The document did not load.', solution: 'Go back to the library and select the files again.' }],
                        steps: docs.length > 1
                            ? [
                                'Fix the cause shown above, then start the batch again from the library.',
                                `Or click Remove from batch to take this document out and send the other ${docs.length - 1} document(s) now. You will see what removing means before anything changes.`
                            ]
                            : ['Fix the cause shown above, then start the batch again from the library.']
                    }
                });
                return;
            }
            if (doc.approvers.length === 0) {
                setActiveDocIndex(i);
                incomplete(`Document ${i + 1} ("${doc.fileName}") has no approver.`, [
                    'This document is now open. In Workflow Setup, search and add at least one approver.',
                    'Click Process Workflow again.'
                ]);
                return;
            }
            const missing = doc.approvers.filter(a => !doc.placeholders.some(p => p.approverId === a.id)).map(a => a.displayName);
            if (missing.length > 0) {
                setActiveDocIndex(i);
                incomplete(`Document ${i + 1} ("${doc.fileName}"): ${missing.length} approver(s) have no initial or signature box: ${missing.join(', ')}.`, [
                    'This document is now open. For each approver listed, click Initial or Signature to add a box, then drag it to the right place.',
                    'Click Process Workflow again.'
                ]);
                return;
            }
        }

        // CHANGE 3b: Enforce a uniform approver order (and membership) across every document in the
        // batch. Each document's ordered approver identity sequence is built from email (falling back
        // to id) so a different order OR a different set of approvers yields a different joined string.
        const seq = (d: IBatchDocument): string => d.approvers.map(a => (a.email || String(a.id)).toLowerCase()).join('||');
        const first = seq(docs[0]);
        const offending = docs.findIndex((d, idx) => idx > 0 && seq(d) !== first);
        if (offending !== -1) {
            setActiveDocIndex(offending);
            incomplete(`All documents in a batch need the same approvers, in the same order. Document ${offending + 1} ("${docs[offending].fileName}") differs from Document 1.`, [
                `This document is now open. Make its approver list match Document 1: add or remove approvers, and use Move Up / Move Down to fix the order.`,
                'If this document really needs different approvers, send it in a separate request instead.',
                'Click Process Workflow again.'
            ]);
            return;
        }

        setBatchNotice(null);
        if (!confirmed) {
            setSendConfirmOpen(true);
            return;
        }
        setIsSaving(true);

        try {
            const sourceUrl = sourcePage || context.pageContext.web.absoluteUrl;
            const esignSiteUrl = `${TENANT_DOMAIN}/${SITES_ESIGN}`;

            // SP for document operations (source site where the files live)
            const spDoc: SPFI = getSP(context, sourceUrl);
            // SP for list operations (eSign site where LIST_PROCESS and LIST_ACTIVITY_LOG live)
            const spList: SPFI = getSP(context, esignSiteUrl);

            // Resolve current user once and share across every document in the batch.
            const currentUser = await spList.web.currentUser();

            // One BatchId for the whole batch; AllOrNothing is the only supported mode today.
            const batchId = generateBatchId();
            const batchMode = "AllOrNothing";

            // All or nothing: the batch is sent only when every document can be processed.
            // Step 1 checks and prepares every document without writing anything.
            const prepared: IPreparedProcess[] = [];
            const problems = new Map<string, IBatchIssue>();
            for (const doc of docs) {
                const problem = await checkBatchDocument(doc, spDoc, spList);
                if (problem) {
                    problems.set(doc.fileRef, problem);
                    continue;
                }
                try {
                    prepared.push(await prepareProcessForDocument({
                        fileRef: doc.fileRef,
                        fileBlob: doc.blob as Blob,
                        approvers: doc.approvers,
                        placeholders: doc.placeholders,
                        // Each batch document carries its own grid boxes (Approval Box) / free texts
                        // so they are embedded into that document's PDF, same as the single flow.
                        gridBoxes: doc.gridBoxes,
                        texts: doc.texts,
                        reviewerCanDownload: doc.reviewerCanDownload,
                        embedQrCode: doc.embedQrCode,
                        currentUserId: currentUser.Id,
                        spDoc: spDoc,
                        spList: spList,
                        batch: { batchId, batchMode }
                    }));
                } catch (prepErr) {
                    console.error(`[InitiateSignature] Could not prepare ${doc.fileRef}`, prepErr);
                    problems.set(doc.fileRef, {
                        name: doc.fileName,
                        cause: 'The PDF could not be processed (the approval box, text or QR code could not be drawn on it). The file may be damaged or password-protected.',
                        solution: 'Open the PDF to check it, save it again as a normal PDF without a password, upload it to the library, then start the batch again.'
                    });
                }
            }

            // Show the problems on the document tabs (and clear ones fixed since the last attempt)
            setBatchDocs(prev => prev.map(d => d.loaded ? { ...d, issue: problems.get(d.fileRef) } : d));
            if (problems.size > 0) {
                const n = problems.size;
                const canRemove = n < docs.length;
                const firstBad = docs.findIndex(d => problems.has(d.fileRef));
                if (firstBad !== -1) setActiveDocIndex(firstBad);
                setBatchNotice({
                    removeRefs: canRemove ? Array.from(problems.keys()) : undefined,
                    notice: {
                        title: 'Batch not sent',
                        summary: `Nothing was sent. ${n} of ${docs.length} document(s) cannot be processed, and a batch is only sent when every document can be.`,
                        issues: Array.from(problems.values()),
                        steps: canRemove
                            ? [
                                'Fix the cause shown for each document, then click Process Workflow again.',
                                `Or click Remove to take ${n === 1 ? 'this document' : 'these documents'} out and send the other ${docs.length - n} document(s) now. You will see what removing means before anything changes.`
                            ]
                            : ['Fix the cause shown for each document, then click Process Workflow again.']
                    }
                });
                return;
            }

            // Step 2: write. A failure here undoes what was written, so the batch is still all or nothing.
            const outcome = await commitBatch(prepared, docs, spDoc, spList, currentUser.Id);
            if (outcome) {
                setBatchNotice({ notice: outcome });
                return;
            }

            setHideDialog(true);
            setHideErrorDialog(true);
            setBatchDialogVisible(true);
        } catch (err) {
            console.error("Error processing batch workflow:", err);
            const why = explainSpError(err, 'request');
            setBatchNotice({
                notice: {
                    title: 'Batch not sent',
                    summary: `The batch could not be started, so nothing was sent. ${why.cause}`,
                    steps: [why.solution, 'Click Process Workflow again.'],
                    detail: why.detail
                }
            });
        } finally {
            setIsSaving(false);
        }
    };

    const activeDoc = isBatchMode ? batchDocs[activeDocIndex] : undefined;

    return (
        <TouchDragProvider>
            <div className={`d-flex flex-column-reverse flex-md-row ${styles.initiateSignature}`} style={{ height: 'calc(100vh - 100px)', overflow: 'hidden' }}>
                <style>{`
            .sidebar-responsive {
                width: 100%;
                height: auto;
                max-height: 40vh;
                overflow-y: auto;
                flex-shrink: 0; /* Prevent sidebar from shrinking */
            }
            .pdf-responsive {
                height: auto;
                min-height: 0; /* Crucial for scrolling in flex column */
                flex-basis: 0; /* Start from 0 and grow */
            }
            @media (min-width: 768px) {
                .sidebar-responsive {
                    width: 350px !important;
                    min-width: 350px !important;
                    height: 100%;
                    max-height: 100%;
                    overflow-y: visible;
                }
                .pdf-responsive {
                    height: 100%;
                    flex-basis: auto;
                }
            }
            /* Visual feedback for touch drag mode */
            .touch-drop-active {
                outline: 3px dashed #0d6efd;
                outline-offset: -3px;
                animation: pulse-border 1s infinite;
            }
            @keyframes pulse-border {
                0%, 100% { outline-color: #0d6efd; }
                50% { outline-color: #6ea8fe; }
            }
        `}</style>

                {/* Main Content: PDF */}
                <div className="flex-grow-1 bg-light position-relative border rounded pdf-responsive d-flex flex-column overflow-hidden">
                    {loading && <div className="p-4">Loading...</div>}

                    {!loading && !fileUrl && <div className="p-4 alert alert-warning m-4">No file loaded. Check URL parameters.</div>}

                    {/* Batch navigation: lets the requestor switch between the N documents, each
                        configured independently. Rendered only in batch mode. */}
                    {isBatchMode && batchDocs.length > 0 && (
                        <div className="sticky-top" style={{ zIndex: 10 }}>
                            <BatchDocStrip
                                activeIndex={activeDocIndex}
                                onSelect={setActiveDocIndex}
                                onRemove={removeBatchDoc}
                                disabled={isSaving}
                                docs={batchDocs.map((d): IBatchDocTab => {
                                    const complete = d.loaded && d.approvers.length > 0 &&
                                        d.approvers.every(a => d.placeholders.some(p => p.approverId === a.id));
                                    return {
                                        key: d.fileRef,
                                        fileName: d.fileName,
                                        status: d.issue ? 'Error' : complete ? 'Ready' : 'To do',
                                        note: d.issue ? d.issue.cause : undefined
                                    };
                                })}
                            />
                        </div>
                    )}

                    {fileUrl && (
                        <>
                            <div className="p-3 border-bottom bg-white sticky-top shadow-sm" style={{ zIndex: 9 }}>
                                <h5 className="m-0 text-truncate" title={fileMetadata?.fileName}>{fileMetadata?.fileName}</h5>
                            </div>
                            <PdfViewer
                                fileUrl={fileUrl}
                                placeholders={placeholders}
                                approvers={approvers}
                                onDrop={handleSignatureDrop}
                                onUpdatePlaceholder={updatePlaceholder}
                                onRemovePlaceholder={removePlaceholder}
                                gridBoxes={gridBoxes}
                                onUpdateGridBox={updateGridBox}
                                onRemoveGridBox={removeGridBox}
                                texts={texts}
                                onUpdateText={updateText}
                                onRemoveText={removeText}
                                selectedId={selectedId}
                                onSelect={setSelectedId}
                                onDocumentLoaded={setNumPages}
                                onVisiblePageChange={setVisiblePage}
                            />
                        </>
                    )}
                </div>

                {/* Sidebar */}
                <div className="shadow-lg sidebar-responsive mb-4 mb-md-0 ms-md-3 border rounded" style={{ zIndex: 100 }}>
                    <Sidebar
                        context={context}
                        approvers={approvers}
                        approvalMap={approvalMap}
                        placeholders={placeholders}
                        onApproversChange={setApprovers}
                        onRemoveApprover={handleRemoveApprover}
                        onSave={() => { (isBatchMode ? handleBatchSubmit() : handleSaveWorkflow()).catch(console.error); }}
                        isSaving={isSaving}
                        fileLoaded={!!fileUrl}
                        validationTriggered={validationTriggered}
                        reviewerCanDownload={reviewerCanDownload}
                        onReviewerCanDownloadChange={setReviewerCanDownload}
                        embedQrCode={embedQrCode}
                        onEmbedQrCodeChange={setEmbedQrCode}
                        placementMode={placementMode}
                        onPlacementModeChange={setPlacementMode}
                        onClearApproverPlaceholders={clearApproverPlaceholders}
                        numPages={numPages}
                        visiblePage={visiblePage}
                        onPlaceAtCenter={placeAtCenter}
                        isFinance={isFinance}
                        gridBoxes={gridBoxes}
                        onAddGridBox={addGridBox}
                        onAddApprovalBoxAutoFill={() => { addApprovalBoxAutoFill().catch(console.error); }}
                        onUpdateGridBox={updateGridBox}
                        onClearGridBoxes={() => setGridBoxes([])}
                        texts={texts}
                        onAddText={addText}
                        onUpdateText={updateText}
                        onClearTexts={() => setTexts([])}
                        selectedId={selectedId}
                    />
                </div>

                {/* Success Dialog */}
                <Dialog
                    hidden={hideDialog}
                    onDismiss={() => {
                        // Redirect on dismiss as well
                        if (fileMetadata && fileMetadata.fileRef) {
                            const redirectUrl = getEncodedFolderUrl(fileMetadata.fileRef, window.location.origin);
                            if (redirectUrl) {
                                window.location.href = redirectUrl;
                            }
                        }
                    }}
                    dialogContentProps={{
                        type: DialogType.normal,
                        title: 'Success',
                        subText: 'Workflow processing initiated successfully!'
                    }}
                    modalProps={{
                        isBlocking: true,
                        styles: { main: { maxWidth: 450 } }
                    }}
                >
                    <DialogFooter>
                        <PrimaryButton onClick={() => {
                            if (fileMetadata && fileMetadata.fileRef) {
                                const redirectUrl = getEncodedFolderUrl(fileMetadata.fileRef, window.location.origin);
                                if (redirectUrl) {
                                    window.location.href = redirectUrl;
                                }
                            }
                        }} text="OK" />
                    </DialogFooter>
                </Dialog>

                {/* Validation Error Dialog */}
                <Dialog
                    hidden={hideErrorDialog}
                    onDismiss={() => setHideErrorDialog(true)}
                    dialogContentProps={{
                        type: DialogType.normal,
                        title: 'Validation Error',
                        subText: 'One or more approvers are missing a specimen box.'
                    }}
                    modalProps={{
                        isBlocking: false,
                        styles: { main: { maxWidth: 450 } }
                    }}
                >
                    <DialogFooter>
                        <PrimaryButton onClick={() => setHideErrorDialog(true)} text="OK" />
                    </DialogFooter>
                </Dialog>

                {/* Pending Process Dialog */}
                <Dialog
                    hidden={!isPendingDialogVisible}
                    onDismiss={() => {
                        if (fileRef) {
                            const redirectUrl = getEncodedFolderUrl(fileRef, window.location.origin);
                            if (redirectUrl) {
                                window.location.href = redirectUrl;
                            }
                        }
                    }}
                    dialogContentProps={{
                        type: DialogType.normal,
                        title: 'Document Processing',
                        subText: 'This document is currently being processed.'
                    }}
                    modalProps={{
                        isBlocking: true,
                        styles: { main: { maxWidth: 450 } }
                    }}
                >
                    <DialogFooter>
                        <PrimaryButton onClick={() => {
                            if (fileRef) {
                                const redirectUrl = getEncodedFolderUrl(fileRef, window.location.origin);
                                if (redirectUrl) {
                                    window.location.href = redirectUrl;
                                }
                            }
                        }} text="OK" />
                    </DialogFooter>
                </Dialog>

                {/* Batch Success Dialog */}
                <Dialog
                    hidden={!batchDialogVisible}
                    onDismiss={() => {
                        if (activeDoc && activeDoc.fileRef) {
                            const redirectUrl = getEncodedFolderUrl(activeDoc.fileRef, window.location.origin);
                            if (redirectUrl) {
                                window.location.href = redirectUrl;
                            }
                        }
                    }}
                    dialogContentProps={{
                        type: DialogType.normal,
                        title: 'Success',
                        subText: `Batch of ${batchDocs.length} document(s) initiated successfully!`
                    }}
                    modalProps={{
                        isBlocking: true,
                        styles: { main: { maxWidth: 450 } }
                    }}
                >
                    <DialogFooter>
                        <PrimaryButton onClick={() => {
                            if (activeDoc && activeDoc.fileRef) {
                                const redirectUrl = getEncodedFolderUrl(activeDoc.fileRef, window.location.origin);
                                if (redirectUrl) {
                                    window.location.href = redirectUrl;
                                }
                            }
                        }} text="OK" />
                    </DialogFooter>
                </Dialog>

                {/* Send confirmation: what is sent, to whom, and what happens after */}
                {(() => {
                    const hasStamps = isBatchMode
                        ? batchDocs.some(d => d.gridBoxes.length > 0 || d.texts.length > 0 || d.embedQrCode)
                        : gridBoxes.length > 0 || texts.length > 0 || embedQrCode;
                    const message = isBatchMode
                        ? `Are you sure you want to send ${batchDocs.length} document(s) for signature as one batch? They go to ${approvers.length} approver(s), who sign in this order:`
                        : `Are you sure you want to send "${fileMetadata?.fileName || 'this document'}" for signature? It goes to ${approvers.length} approver(s), who sign in this order:`;
                    const consequences = [
                        ...(hasStamps ? ['The approval box, text and QR code you added are drawn permanently onto the PDF.'] : []),
                        ...(isBatchMode ? [
                            'Each document becomes its own request, linked in one batch.',
                            'All documents are checked first. If any one of them cannot be processed, none is sent and you see which one and why.'
                        ] : []),
                        'The first approver receives the task right away.',
                        isBatchMode
                            ? 'After sending, it can only be stopped with Cancel Batch (all documents) or Canceled Request (one document) in the library.'
                            : 'After sending, it can only be stopped with Canceled Request in the library.'
                    ];
                    return (
                        <ConfirmDialog
                            hidden={!sendConfirmOpen}
                            title="Send signature request?"
                            message={message}
                            consequences={consequences}
                            confirmText={isBatchMode ? `Yes, send ${batchDocs.length} document(s)` : 'Yes, send request'}
                            cancelText="Back to editing"
                            onCancel={() => setSendConfirmOpen(false)}
                            onConfirm={() => {
                                setSendConfirmOpen(false);
                                (isBatchMode ? handleBatchSubmit(true) : handleSaveWorkflow(true)).catch(console.error);
                            }}
                        >
                            <ol style={{ margin: 0, paddingLeft: 20 }}>
                                {approvers.map(a => <li key={a.id}>{a.displayName}</li>)}
                            </ol>
                        </ConfirmDialog>
                    );
                })()}

                {/* Batch notice: what failed, why, and how to fix it */}
                <Dialog
                    hidden={!batchNotice || !!removeConfirmRefs}
                    onDismiss={() => { if (!batchNotice?.backToLibrary) setBatchNotice(null); }}
                    dialogContentProps={{
                        type: DialogType.normal,
                        title: batchNotice?.notice.title
                    }}
                    modalProps={{
                        isBlocking: !!batchNotice?.backToLibrary,
                        styles: { main: { maxWidth: 600, minWidth: 'min(600px, 92vw)' } }
                    }}
                >
                    {batchNotice && <BatchNoticeBody notice={batchNotice.notice} />}
                    <DialogFooter>
                        {batchNotice?.removeRefs && batchNotice.removeRefs.length > 0 && (
                            <DefaultButton
                                onClick={() => setRemoveConfirmRefs(batchNotice.removeRefs as string[])}
                                text={batchNotice.removeRefs.length === 1 ? 'Remove from batch...' : `Remove ${batchNotice.removeRefs.length} from batch...`}
                            />
                        )}
                        {batchNotice?.backToLibrary
                            ? <PrimaryButton onClick={() => { window.location.href = libraryUrl(); }} text="Back to library" />
                            : <PrimaryButton onClick={() => setBatchNotice(null)} text="OK" />}
                    </DialogFooter>
                </Dialog>

                {/* Remove from batch: explain what removing does before anything changes */}
                {(() => {
                    const refs = removeConfirmRefs || [];
                    const names = batchDocs.filter(d => refs.indexOf(d.fileRef) !== -1).map(d => d.fileName);
                    const left = batchDocs.length - names.length;
                    return (
                        <ConfirmDialog
                            hidden={!removeConfirmRefs}
                            title={names.length === 1 ? 'Remove this document from the batch?' : `Remove ${names.length} documents from the batch?`}
                            message={`${names.length === 1 ? 'This document is' : 'These documents are'} taken out of the batch on this page only:`}
                            consequences={[
                                'The files stay in the library, unchanged. Nothing is sent for them, and no approver is notified.',
                                left > 0
                                    ? `The other ${left} document(s) stay in the batch with their approvers, boxes and settings. Click Process Workflow to send them.`
                                    : 'No document would be left in the batch, so you go back to the library.',
                                'To get the removed documents signed later, select them in the library and send a new request.',
                                'Removing cannot be undone on this page: to add a document back, start the batch again from the library.'
                            ]}
                            confirmText={names.length === 1 ? 'Yes, remove it' : `Yes, remove ${names.length}`}
                            cancelText="Back"
                            onConfirm={() => { setRemoveConfirmRefs(null); removeBatchDocs(refs); }}
                            onCancel={() => setRemoveConfirmRefs(null)}
                        >
                            <ul style={{ margin: 0, paddingLeft: 20, wordBreak: 'break-all' }}>
                                {names.map(n => <li key={n}>{n}</li>)}
                            </ul>
                        </ConfirmDialog>
                    );
                })()}
            </div>
        </TouchDragProvider>
    );
};

export default InitiateSignature;
