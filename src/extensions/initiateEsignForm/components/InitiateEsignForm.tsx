import * as React from "react";
import { Log } from "@microsoft/sp-core-library";
import { Stack, Spinner, SpinnerSize, MessageBar, MessageBarType, Dialog, DialogType, DialogFooter, PrimaryButton, DefaultButton, Pivot, PivotItem, Checkbox, Text } from "@fluentui/react";
import { Document, Page, pdfjs } from 'react-pdf';
import type { PDFDocument } from 'pdf-lib'; // Drawing lives in PdfUtils; the type is used for the remark callback
import 'react-pdf/dist/Page/AnnotationLayer.css';
import 'react-pdf/dist/Page/TextLayer.css';
import { getSP, getGraph } from "../../../common/pnpjsConfig";
import { SPFI, SPFx } from "@pnp/sp";
import { GraphFI } from "@pnp/graph";
import { Web } from "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/files";
import SignaturePad from "signature_pad";
import { TENANT_DOMAIN, LIST_ACTIVITY_LOG, LIST_PROCESS, SITE_REDIRECT, DATABASE_SPECIMEN } from "../../../common/constants";

// Centralized Models
import {
    IInitiateEsignFormProps,
    IInitiateEsignFormState,
    IDrawingHelper,
    ITextAnnotation
} from "../../../common/models/IEsignState";
import { IBatchTabView, ITabRuntime } from "../../../common/models/IBatchTabs";

// Services
import { UserService, EsignDataService, IEsignDataResult } from "../../../common/services";

// Utilities
import { CanvasUtils, PdfUtils, getSiteUrlFromPath, formatBadgeNumber, isTabReadOnly } from "../../../common/utils";

import styles from "./InitiateEsignForm.module.scss";

// Components
import { AnnotationToolbar, AnnotationMode } from "./AnnotationToolbar";
import { BatchTabStrip, BatchSavingOverlay, BatchStepDialog } from "./BatchTabStrip";
import { ITabDocState, NEW_TAB_RUNTIME, registerEntryTab, isDocumentHashMismatch, prepareTabSwitch, applyTabDocState, loadAndResolveTab, redrawPageOverlay, discoverBatchTabs, buildTabStripViews, hasUnsavedBatchWork,
    ITabOutcome, recheckTabStatus, recheckBeforeDecision, applyOutcomeToState, needsStatusRecheck, recordInitialRotation,
    completeBatchDecision, nextActionableTabId, decisionFailedPatch, toTabDocState, seedCompletedTabs } from "./BatchTabController";
import { BatchTabNotice } from "./BatchTabNotice";
import { ApproveDialog } from "./ApproveDialog";
import { RejectDialog } from "./RejectDialog";
import { IRemarkWriter, prepareRemarkWriter, saveRemarkState, REMARKS_UNAVAILABLE_MESSAGE } from "./ApprovalRemarks";
import SignatureLogDialog from "../../initiateEsign/components/SignatureLogDialog";
import { generatePDFHash } from "../../../common/utils/HashHelper";

// Worker Setup - Create Blob URL from bundled worker content
// eslint-disable-next-line @typescript-eslint/no-var-requires
const workerContent = require('../../../common/assets/pdf.worker.min.js');
const workerBlob = new Blob([typeof workerContent === 'string' ? workerContent : workerContent.default || ''], { type: 'application/javascript' });
pdfjs.GlobalWorkerOptions.workerSrc = URL.createObjectURL(workerBlob);

// Interfaces now imported from ../../../common/models/IEsignState

const LOG_SOURCE: string = "InitiateEsignForm";

export default class InitiateEsignForm extends React.Component<IInitiateEsignFormProps, IInitiateEsignFormState> {
    private _containerRef = React.createRef<HTMLDivElement>();
    private _drawingHelper: IDrawingHelper = { isDrawing: false, currentPath: [], x: 0, y: 0 };

    // Signature Pad Refs
    private _signaturePad: SignaturePad | undefined = undefined;
    // private _signaturePadCanvasRef = React.createRef<HTMLCanvasElement>(); // Removed in favor of callback
    // private _signaturePadHelper: IDrawingHelper = { isDrawing: false, currentPath: [], x: 0, y: 0 }; // Removed

    // Batch tabs (instance fields, not React state, so they do not trigger renders)
    private _snapshots = new Map<number, ITabDocState>();  // taskId → saved document state
    private _tabMeta = new Map<number, ITabRuntime>();     // taskId → loaded flag, initialRotation, rotationKnown, result flags
    private _isUnmounted = false;                          // guards async work that finishes after unmount
    private _entryLoadSeq = 0;                             // incremented per entry load; stale discoveries are dropped
    private _tabLoadSeq = new Map<number, number>();       // taskId → sequence of its latest tab load; older results are dropped
    private _statusSeq = 0;                                // incremented per status re-read; older results are dropped
    private _entryInitialRotation: number | undefined = undefined; // page-1 rotation of the entry document, once read
    private _allowUnload = false;                          // set before the batch success-dialog redirect

    constructor(props: IInitiateEsignFormProps) {
        super(props);
        // Calculate initial width based on window size for mobile
        const isMobile = typeof window !== 'undefined' && window.innerWidth <= 768;
        const initialWidth = isMobile ? Math.min(window.innerWidth - 32, 600) : 600;
        
        this.state = {
            fileUrl: undefined,
            numPages: undefined,
            currentWidth: initialWidth,
            loading: true,
            error: undefined,
            placeholders: [],

            annotationMode: 'view',
            rotation: 0,
            paths: [],
            texts: [],
            penColor: '#ff0000',  // Default red
            penSize: 2,           // Default size
            textSize: 14,         // Default text size

            isSaving: false,
            editingTextId: undefined,
            draggingTextId: undefined,
            isRejectDialogOpen: false,
            rejectComment: '',
            rejectCommentError: '',
            isSuccessDialogOpen: false,

            isBlockingDialogOpen: false,
            blockingDialogTitle: '',
            blockingDialogMessage: '',

            isSignatureDialogOpen: false,
            activePlaceholderIndex: -1,
            userSignatureData: undefined,
            isSignatureLoading: false,
            signatureError: '',
            isValidationErrorOpen: false,
            successMessage: '',
            isApproveDialogOpen: false,
            approveComment: '',
            approveRemarks: '',
            isLogDialogOpen: false,

            isFileNotFoundDialogOpen: false,
            fileNotFoundProcessId: undefined
        };
    }

    public async componentDidMount(): Promise<void> {
        Log.info(LOG_SOURCE, "React Element: InitiateEsignForm mounted");
        this._updateWidth();
        window.addEventListener("resize", this._updateWidth);

        try {
            const graph: GraphFI = getGraph(this.props.context);
            const employeeId = await UserService.getCurrentUserEmployeeId(graph);
            this.setState({ currentUserId: formatBadgeNumber(employeeId) });
        } catch (e) {
            console.error("Failed to fetch user profile", e);
        }

        await this._fetchFile();
    }

    public componentWillUnmount(): void {
        Log.info(LOG_SOURCE, "React Element: InitiateEsignForm unmounted");
        this._isUnmounted = true;
        window.removeEventListener("resize", this._updateWidth);
        window.removeEventListener("beforeunload", this._onBeforeUnload);
        // Active document plus every batch snapshot; a URL shared by state and a snapshot is revoked once
        const urls = new Set<string>();
        if (this.state.fileUrl) urls.add(this.state.fileUrl);
        this._snapshots.forEach(s => { if (s.fileUrl) urls.add(s.fileUrl); });
        urls.forEach(url => URL.revokeObjectURL(url));
    }

    /** Batch mode only: leave-page prompt while a tab that is not Approved, Rejected, or Canceled has unsaved work (Req 9.4, 9.7, 9.8). */
    private _onBeforeUnload = (e: BeforeUnloadEvent): void => {
        if (this._allowUnload || !hasUnsavedBatchWork(this.state, this._tabMeta, this._snapshots)) return;
        e.preventDefault();
        e.returnValue = '';
    };

    public componentDidUpdate(prevProps: IInitiateEsignFormProps, prevState: IInitiateEsignFormState): void {
        if (prevState.paths !== this.state.paths || prevState.currentWidth !== this.state.currentWidth || prevState.rotation !== this.state.rotation) {
            // Re-draw all canvases
            if (this.state.numPages) {
                for (let i = 1; i <= this.state.numPages; i++) {
                    const canvas = this._containerRef.current?.querySelector(`canvas[data-page="${i}"]`) as HTMLCanvasElement;
                    if (canvas) {
                        CanvasUtils.drawPathsOnCanvas(canvas, this.state.paths, i);
                    }
                }
            }
        }

        // Auto-scroll logic removed as per user request (only scroll on validation error)
        // if (prevState.loading === true && this.state.loading === false && this.state.fileUrl) {
        //     setTimeout(() => this._scrollToFirstUnsignedPlaceholder(), 1500);
        // }
    }

    /** Task being acted on: the active tab in batch mode, otherwise the form's own item. */
    private _activeTaskId = (): number | undefined => this.state.activeTaskId ?? this.props.context.itemId;

    /** True only when batch discovery found more than one tab. */
    private _isBatch = (): boolean => !!this.state.batchTabs && this.state.batchTabs.length > 1;

    private _updateWidth = (): void => {
        if (typeof window === 'undefined') return;
        if (this._containerRef.current) {
            const containerWidth = this._containerRef.current.clientWidth;
            // Mobile: use most of the screen width, Desktop: use container width with padding
            const isMobile = window.innerWidth <= 768;
            const padding = isMobile ? 16 : 40;
            const maxWidth = isMobile ? window.innerWidth - 32 : containerWidth - padding;
            this.setState({ currentWidth: maxWidth > 0 ? maxWidth : 600 });
        }
    };

    private _fetchFile = async (): Promise<void> => {
        const loadSeq = ++this._entryLoadSeq;
        try {
            const result = await EsignDataService.getFileAndMetadata(this.props.context, { allowCompleted: true });

            // FIN_CC viewer (not on the task): view-only, whatever the task status
            if (result.isCcViewer) {
                await this._openCcEntry(loadSeq, result);
                return;
            }

            // Already Approved or Rejected: view-only inside its batch, otherwise the "Action Already Taken" dialog
            if (EsignDataService.isCompletedTaskStatus(result.taskStatus)) {
                await this._openCompletedEntry(loadSeq, result);
                return;
            }

            this.setState({
                fileUrl: result.fileUrl,
                loading: false,
                placeholders: result.placeholders,
                serverRelativeUrl: result.serverRelativeUrl,
                processId: result.processId,
                processTitle: result.processTitle,
                signingUserId: result.firstAssignedUserId,
                signingUserDisplayName: result.signerName,
                isDownloadable: result.isDownloadable,
                isSecretaryOnly: result.isSecretaryOnly,
                remarksArea: result.remarksArea,
                remarksLabel: result.remarksLabel
            });

            // Hash Verification (shared with batch tab loads)
            if (await isDocumentHashMismatch(result.fileUrl, result.hashHex)) {
                await this._cancelProcess(result.processId, "Document Hash Mismatch");
                this.setState({
                    isBlockingDialogOpen: true,
                    blockingDialogTitle: "Document Integrity Error",
                    blockingDialogMessage: "The document source has been modified externally. The process has been automatically canceled."
                });
                return; // Entry document is not usable: no batch discovery (D10)
            }

            // Entry document is usable: discover batch siblings in the background.
            if (!this.state.isBlockingDialogOpen && !this.state.isFileNotFoundDialogOpen) {
                this._discoverBatch(loadSeq, result.processId).catch((discErr) => {
                    console.error("Batch discovery failed", discErr);
                });
            }

        } catch (err) {
            console.error("Error fetching file:", err);

            // Check if error has title property (from validation)
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            const error = err as any;
            if (error.title) {
                this.setState({
                    loading: false,
                    isBlockingDialogOpen: true,
                    blockingDialogTitle: error.title,
                    blockingDialogMessage: error.message,
                    blockingDialogDetails: error.details
                });
            } else {
                const errorMessage = error.message || "Failed to load document.";

                // "does not exist" is what SharePoint answers both for a missing file and for a file or
                // list the approver has no access to. The approver cannot tell which, so the request is
                // never canceled from here: explain and let the requestor or an admin check it.
                if (errorMessage.indexOf("does not exist") !== -1) {
                    const details: { label: string; value: string }[] = [];
                    if (this.props.context.itemId) {
                        try {
                            const sp = getSP(this.props.context);
                            // eslint-disable-next-line @typescript-eslint/no-explicit-any
                            const item: any = await sp.web.lists.getById(this.props.context.list.guid.toString())
                                .items.getById(this.props.context.itemId)
                                .select("ProcessID/Title")
                                .expand("ProcessID")();
                            if (item && item.ProcessID && item.ProcessID.Title) details.push({ label: "Request", value: item.ProcessID.Title });
                        } catch (pidErr) {
                            console.warn("Could not read the request code", pidErr);
                        }
                    }
                    details.push(
                        { label: "Likely cause", value: "You do not have access to the file (or to the eSign lists), or the file was moved, renamed or deleted." },
                        { label: "What to do", value: "Ask the requestor (or an eSign admin) to check that the file is still in its place and that you have access to it, then open this task again." }
                    );
                    this.setState({
                        loading: false,
                        isBlockingDialogOpen: true,
                        blockingDialogTitle: "Document Cannot Be Opened",
                        blockingDialogMessage: "This document could not be opened for you. The request was not canceled and is still waiting for your decision.",
                        blockingDialogDetails: details
                    });
                    return;
                }

                this.setState({ loading: false, error: errorMessage });
            }
        }
    };

    /** Background batch discovery after a usable entry load (Req 1.1-1.10, D9, D10). Errors keep single-document mode. */
    private _discoverBatch = async (loadSeq: number, entryProcessId: number): Promise<void> => {
        const entryTaskId = this.props.context.itemId;
        const isStale = (): boolean => this._isUnmounted || loadSeq !== this._entryLoadSeq ||
            !!this.state.isBlockingDialogOpen || !!this.state.isFileNotFoundDialogOpen || this.state.processId !== entryProcessId;
        if (!entryTaskId || !entryProcessId) return;
        // 15 s limit and logging in discoverBatchTabs; undefined (error, timeout, one tab: D9) keeps single-document mode.
        const found = await discoverBatchTabs(this.props.context, entryProcessId, entryTaskId, isStale);
        if (!found || isStale()) return;
        registerEntryTab(this.state, this._tabMeta, this._snapshots, entryTaskId, this._entryInitialRotation);
        seedCompletedTabs(this._tabMeta, found.tabs, entryTaskId);
        this.setState({ batchTabs: found.tabs, activeTaskId: entryTaskId, batchMode: found.batchMode });
        window.addEventListener("beforeunload", this._onBeforeUnload); // batch mode only (Req 9.4)
    };

    /**
     * Entry task already Approved or Rejected. In a batch, the batch opens on this tab view-only (no placeholders,
     * "Already ..." notice, decisions blocked) so the other documents stay reachable. A single document, or a failed
     * discovery, shows today's "Action Already Taken" dialog. The document is not shown before that is decided.
     */
    private _openCompletedEntry = async (loadSeq: number, result: IEsignDataResult): Promise<void> => {
        const entryTaskId = this.props.context.itemId;
        const isStale = (): boolean => this._isUnmounted || loadSeq !== this._entryLoadSeq;
        const found = entryTaskId ? await discoverBatchTabs(this.props.context, result.processId, entryTaskId, isStale) : undefined;
        if (isStale()) { URL.revokeObjectURL(result.fileUrl); return; }

        if (!found || !entryTaskId) {
            URL.revokeObjectURL(result.fileUrl);
            const dialog = EsignDataService.getCompletedTaskError(result.taskStatus as string);
            this.setState({ loading: false, isBlockingDialogOpen: true, blockingDialogTitle: dialog.title, blockingDialogMessage: dialog.message });
            return;
        }

        // A mismatch only shows the integrity notice: a completed task never cancels the process
        const hashMismatch = await isDocumentHashMismatch(result.fileUrl, result.hashHex);
        if (isStale()) { URL.revokeObjectURL(result.fileUrl); return; }

        // Meta and snapshot first, then one state update, so the tab is never shown editable outside batch mode
        const docState = toTabDocState(result, hashMismatch);
        const next = applyTabDocState(this.state, docState, entryTaskId);
        registerEntryTab(next, this._tabMeta, this._snapshots, entryTaskId, undefined, result.taskStatus);
        seedCompletedTabs(this._tabMeta, found.tabs, entryTaskId);
        this.setState(prev => ({ ...applyTabDocState(prev, docState, entryTaskId), batchTabs: found.tabs, batchMode: found.batchMode }));
        window.addEventListener("beforeunload", this._onBeforeUnload); // batch mode only (Req 9.4)
    };

    /** FIN_CC entry: shown view-only at once (no placeholders, "View Only" notice, no hash-mismatch cancel), then every batch document becomes a tab. */
    private _openCcEntry = async (loadSeq: number, result: IEsignDataResult): Promise<void> => {
        const entryTaskId = this.props.context.itemId;
        const isStale = (): boolean => this._isUnmounted || loadSeq !== this._entryLoadSeq || this.state.processId !== result.processId;
        const hashMismatch = await isDocumentHashMismatch(result.fileUrl, result.hashHex);
        if (this._isUnmounted || loadSeq !== this._entryLoadSeq) { URL.revokeObjectURL(result.fileUrl); return; }
        const docState = toTabDocState(result, hashMismatch);
        this.setState({ ...docState });
        if (!entryTaskId) return;
        const found = await discoverBatchTabs(this.props.context, result.processId, entryTaskId, isStale, true);
        if (!found || isStale()) return;
        const completedStatus = result.taskStatus && result.taskStatus !== 'Pending' ? result.taskStatus : undefined;
        registerEntryTab(this.state, this._tabMeta, this._snapshots, entryTaskId, this._entryInitialRotation, completedStatus, true);
        seedCompletedTabs(this._tabMeta, found.tabs, entryTaskId);
        this.setState({ batchTabs: found.tabs, activeTaskId: entryTaskId, batchMode: found.batchMode });
        window.addEventListener("beforeunload", this._onBeforeUnload); // a tab where the viewer is also an approver can hold unsaved work (Req 9.4)
    };

    /** Tab switching is blocked while saving or while any dialog is open. */
    private _isTabSwitchDisabled = (): boolean => !!(this.state.isSaving || this.state.isSignatureDialogOpen || this.state.isSignatureLoading ||
        this.state.isApproveDialogOpen || this.state.isRejectDialogOpen || this.state.isBatchStepDialogOpen || this.state.isBatchDecisionError);

    /**
     * Close button (D12, Req 5.9, 5.10): leaves the batch for the Redirect_Page without writing
     * to SharePoint. Ignored while a save is running. Does not call props.onClose().
     */
    private _closeBatch = (): void => { if (!this.state.isSaving) window.location.href = `${TENANT_DOMAIN}/${SITE_REDIRECT}`; };

    /** Saves the active tab's snapshot, then restores the target snapshot or starts its first load (Req 3.1-3.5, 8.1-8.5, 9.1-9.3). */
    private _selectTab = (taskId: number): void => {
        if (!this._isBatch() || this._isTabSwitchDisabled() || taskId === this.state.activeTaskId) return;
        const { docState, needsLoad } = prepareTabSwitch(this.state, this._snapshots, taskId);
        if (!this._tabMeta.has(taskId)) this._tabMeta.set(taskId, { ...NEW_TAB_RUNTIME });
        this._drawingHelper = { isDrawing: false, currentPath: [], x: 0, y: 0 };
        this.setState(prev => applyTabDocState(prev, docState, taskId));
        if (needsLoad) this._loadTab(taskId).catch(err => console.error("Batch tab load failed", err)); // first-visit load counts as the re-read
        else if (!docState.loading && needsStatusRecheck(this._tabMeta.get(taskId))) this._recheckTabStatus(taskId).catch(err => console.error("Status re-read failed", err));
    };

    /** Re-reads a restored tab's task and process status, controls disabled meanwhile (Req 7.2-7.7). Stale results are dropped. */
    private _recheckTabStatus = async (taskId: number | undefined = this.state.activeTaskId): Promise<void> => {
        if (taskId === undefined) return;
        const seq = ++this._statusSeq;
        this.setState({ isTabStatusChecking: true });
        const outcome = await recheckTabStatus(getSP(this.props.context), this.props.context.list.guid.toString(), taskId);
        if (!this._isUnmounted && seq === this._statusSeq && this.state.activeTaskId === taskId) this._applyTabOutcome(taskId, outcome);
    };

    /** Applies a status/load/cancel outcome to the active tab: `_tabMeta`, notice, discarded Tab_Work; ends the re-read. */
    private _applyTabOutcome = (taskId: number, outcome: ITabOutcome): void => {
        const meta = this._tabMeta.get(taskId) || { ...NEW_TAB_RUNTIME };
        this._tabMeta.set(taskId, { ...meta, ...outcome.meta });
        this.setState(prev => applyOutcomeToState(prev, outcome, meta.initialRotation));
    };

    /** First load of a batch tab, limited to 60 s (Req 10.1, 10.9-10.11). Stored as the tab snapshot, applied only if still active,
     *  never opens blocking dialogs. A result after a newer load of the tab, an entry reload, or unmount is dropped. */
    private _loadTab = async (taskId: number): Promise<void> => {
        const seq = (this._tabLoadSeq.get(taskId) ?? 0) + 1;
        this._tabLoadSeq.set(taskId, seq);
        const entrySeq = this._entryLoadSeq;
        const isStale = (): boolean => this._isUnmounted || this._tabLoadSeq.get(taskId) !== seq || entrySeq !== this._entryLoadSeq || !this._isBatch();
        // Errors become a notice and Error / Canceled / mapped status; a hash mismatch cancels only this tab's process (Req 10.2, 10.3).
        const resolved = await loadAndResolveTab(this.props.context, taskId, 60_000, isStale, (processId, details, title) => this._cancelProcess(processId, details, taskId, title));
        if (!resolved) return;
        const { docState, meta: changes } = resolved;
        this._tabMeta.set(taskId, { ...(this._tabMeta.get(taskId) || NEW_TAB_RUNTIME), ...changes });
        this._snapshots.set(taskId, docState);
        if (this.state.activeTaskId === taskId) this.setState(prev => applyTabDocState(prev, docState, taskId));
        else this.forceUpdate(); // refresh the tab strip status
    };

    /** Active batch tab is done, in Error, or shows a notice: annotation, signing and decisions are blocked. */
    private _isActiveReadOnly = (): boolean => this._isBatch() && this.state.activeTaskId !== undefined &&
        isTabReadOnly(this._tabMeta.get(this.state.activeTaskId), this.state.placeholders, !!this.state.tabNotice);

    /** Tab strip views with derived statuses; a tab whose document is loading shows a spinner (Req 10.10). */
    private _tabViews = (): IBatchTabView[] => buildTabStripViews(this.state, this._tabMeta, this._snapshots);

    private _scrollToFirstUnsignedPlaceholder = (): void => {
        const { placeholders, loading, error } = this.state;
        if (loading || error || !placeholders || placeholders.length === 0) return;

        // Find first unsigned placeholder index
        const firstUnsignedIndex = placeholders.findIndex(p => !p.signatureData);

        if (firstUnsignedIndex !== -1) {
            // Find the specific placeholder element by ID
            const element = document.getElementById(`placeholder-${firstUnsignedIndex}`);
            if (element) {
                element.scrollIntoView({ behavior: 'smooth', block: 'center' });
                Log.info(LOG_SOURCE, `Auto-scrolled to unsigned placeholder #${firstUnsignedIndex}`);
            }
        }
    };

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    private _onDocumentLoadSuccess = async (pdf: any): Promise<void> => {
        const numPages = pdf.numPages;
        this.setState({ numPages });

        // Get rotation of the first page to set initial view correctly.
        // A batch tab whose initial rotation is already known keeps its restored rotation.
        const tabId = this.state.activeTaskId;
        if (tabId !== undefined && this._tabMeta.get(tabId)?.rotationKnown) return;
        try {
            const page = await pdf.getPage(1);
            if (tabId !== undefined && this.state.activeTaskId !== tabId) return; // tab switched while reading
            const rotation = page.rotate || 0;
            this.setState({ rotation: rotation });
            // Initial rotation of the entry document or active tab, the first time it is read
            this._entryInitialRotation = recordInitialRotation(this._tabMeta, this.state.activeTaskId, this._entryInitialRotation, rotation);
        } catch (e) {
            console.warn("Failed to get page rotation", e);
        }
    };

    /** Batch decision saved: recorded on the active tab only, then the step dialog or the batch summary (Req 5.1-5.3, 6.4, 11.6). */
    private _completeBatchDecision = (decision: 'Approved' | 'Rejected'): void => {
        const { meta, statePatch } = completeBatchDecision(this.state, this._tabMeta, this._snapshots, decision);
        this._tabMeta = meta;
        this.setState(prev => ({ ...prev, ...statePatch }));
    };

    /** OK on the step dialog: closes it first (tab switching is blocked while open), then shows the next Pending/Signed tab (Req 5.2). */
    private _closeBatchStepDialog = (): void => this.setState({ isBatchStepDialogOpen: false }, () => {
        const next = nextActionableTabId(this.state, this._tabMeta, this._snapshots);
        if (next !== undefined) this._selectTab(next);
    });

    private _handleModeChange = (mode: AnnotationMode): void => {
        this.setState({ annotationMode: mode });
    };

    private _handleRotate = (): void => {
        this.setState((prev) => ({ rotation: (prev.rotation + 90) % 360 }));
    };

    private _handleClear = (): void => {
        if (confirm("Are you sure you want to clear all annotations?")) {
            this.setState({ paths: [], texts: [] });
        }
    };

    private _handleUndo = (): void => {
        this.setState(prev => {
            if (prev.paths.length > 0) {
                const newPaths = [...prev.paths];
                newPaths.pop(); // Remove last path
                return { paths: newPaths };
            }
            return null; // eslint-disable-line @rushstack/no-new-null
        });
    };

    private _handleReject = (): void => {
        this.setState({ isRejectDialogOpen: true });
    };

    private _handleDownloadPdf = async (): Promise<void> => {
        if (!this.state.fileUrl) return;
        try {
            const response = await fetch(this.state.fileUrl);
            const blob = await response.blob();
            const fileName = this.state.serverRelativeUrl
                ? this.state.serverRelativeUrl.split('/').pop() || 'document.pdf'
                : 'document.pdf';
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = fileName;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(url);
        } catch (err) {
            console.error('Error downloading PDF:', err);
        }
    };

    private _closeRejectDialog = (): void => {
        this.setState({ isRejectDialogOpen: false, isRejectConfirmOpen: false, rejectComment: '', rejectCommentError: '' });
    };

    /** Reject step 1 -> 2: with a reason entered, ask "Reject this document?" before writing anything. */
    private _requestRejectConfirm = (): void => {
        if (!this.state.rejectComment || this.state.rejectComment.trim().length === 0) {
            this.setState({ rejectCommentError: "Reason for rejection is required." });
            return;
        }
        this.setState({ isRejectConfirmOpen: true });
    };

    /** Reject step 2 confirmed: run the reject (progress shows in the reason dialog). */
    private _confirmReject = (): void => {
        this.setState({ isRejectConfirmOpen: false });
        this._submitReject().catch(console.error);
    };

    private _closeSuccessDialog = (): void => {
        if (this._isBatch()) this._allowUnload = true; // batch summary OK: leave without the prompt (Req 5.4, 9.8)
        this.setState({ isSuccessDialogOpen: false });
        this.props.onClose();
    };

    /** Client info saved with the decision; decidedOn is the decision time shown in the logs (Modified can change later). */
    private _getClientInfo = async (): Promise<string> => {
        const decidedOn = new Date().toISOString();
        try {
            const response = await fetch('https://ipapi.co/json/');
            const data = await response.json();
            return JSON.stringify({
                ip: data.ip,
                country: data.country_name,
                agent: navigator.userAgent,
                decidedOn
            });
        } catch (e) {
            console.warn("Failed to fetch client info", e);
            return JSON.stringify({
                ip: "Unknown",
                country: "Unknown",
                agent: navigator.userAgent,
                decidedOn
            });
        }
    };

    private _closeSignatureDialog = (): void => {
        this.setState({
            isSignatureDialogOpen: false,
            activePlaceholderIndex: -1,
            userSignatureData: undefined,
            signatureError: '',
            // Reset Pad state
            signatureDialogTab: 'saved',
            newSignatureData: undefined,
            saveAsDefault: false,
            signAll: false
        });
    };

    private _handlePlaceholderClick = async (index: number): Promise<void> => {

        if (this.state.isSecretaryOnly || this.state.isCcViewer || this._isActiveReadOnly() || this.state.isTabStatusChecking) {
            return;
        }

        this.setState({
            isSignatureDialogOpen: true,
            activePlaceholderIndex: index,
            isSignatureLoading: true,
            signatureError: '',
            userSignatureData: undefined, // Reset previous data to ensure fresh fetch
            // Reset Pad state
            signatureDialogTab: 'saved', // Default to saved
            newSignatureData: undefined,
            saveAsDefault: false,
            signAll: false
        });

        try {
            const placeholder = this.state.placeholders[index];
            // We could use placeholder.type if we had distinguished it, but we have 'initial' | 'signature'.
            // Let's rely on that.
            const isInitial = placeholder.type === 'initial';

            await this._fetchUserSignature(isInitial);

        } catch (err) {
            console.error("Error handling placeholder click:", err);
            this.setState({ isSignatureLoading: false, signatureError: "Failed to load signature." });
        }
    };

    private _fetchUserSignature = async (isInitial: boolean): Promise<void> => {
        try {
            const sp: SPFI = getSP(this.props.context);

            const currentUser = !this.state.signingUserId ? await sp.web.currentUser() : undefined;
            const userId = this.state.signingUserId || currentUser?.Id;
            if (!userId) throw new Error("Could not determine user ID");

            let blob: Blob | undefined;

            const tryFetch = async (ext: string): Promise<Blob> => {
                const filename = `${userId}-${isInitial ? 'initial' : 'signature'}.${ext}`;
                const file = sp.web.getFolderByServerRelativePath(DATABASE_SPECIMEN).files.getByUrl(filename);
                return await file.getBlob();
            };

            try {
                blob = await tryFetch('png');
            } catch {
                try {
                    blob = await tryFetch('jpg');
                } catch {
                    blob = await tryFetch('jpeg');
                }
            }

            if (!blob) throw new Error("Signature file not found");

            // Convert to Data URL
            const reader = new FileReader();
            reader.readAsDataURL(blob);
            reader.onloadend = () => {
                const base64data = reader.result as string;
                this.setState({
                    userSignatureData: base64data,
                    isSignatureLoading: false
                });
            };

        } catch (err) {
            console.warn("Signature file not found:", err);

            let errorMessage = `Signature Specimen not found. Please ensure "${isInitial ? 'Initial' : 'Signature'}" is uploaded to Specimen library (PNG/JPG).`;

            const { signingUserId, signingUserDisplayName } = this.state;

            if (signingUserId) {
                errorMessage = `Signature Specimen for the assigned user (${signingUserDisplayName || signingUserId}) was not found. Please ask them to update their signature in the registered page.`;
            }

            this.setState({
                isSignatureLoading: false,
                signatureError: errorMessage
            });
        }
    };

    private _saveSignatureSpecimen = async (dataUrl: string, isInitial: boolean): Promise<void> => {
        try {
            const sp: SPFI = getSP(this.props.context);
            const currentUser = await sp.web.currentUser();
            const userId = currentUser.Id;
            const filename = `${userId}-${isInitial ? 'initial' : 'signature'}.png`;

            const res = await fetch(dataUrl);
            const blob = await res.blob();

            await sp.web.getFolderByServerRelativePath(DATABASE_SPECIMEN)
                .files.addUsingPath(filename, blob, { Overwrite: true });

        } catch (err) {
            console.error("Failed to save specimen:", err);
        }
    };

    private _confirmSignature = async (): Promise<void> => {
        let dataToApply = this.state.userSignatureData;

        if (this.state.signatureDialogTab === 'draw') {
            dataToApply = this.state.newSignatureData;
        }

        if (this.state.activePlaceholderIndex !== undefined && this.state.activePlaceholderIndex >= 0 && dataToApply) {
            // Check if we are drawing and want to save as default
            if (this.state.signatureDialogTab === 'draw' && this.state.saveAsDefault) {
                const p = this.state.placeholders[this.state.activePlaceholderIndex];
                const isInitial = p.type === 'initial';
                this.setState({ isSignatureLoading: true });
                // Save the raw drawing as specimen
                await this._saveSignatureSpecimen(dataToApply, isInitial);
                this.setState({ isSignatureLoading: false });
            }

            const activePlaceholder = this.state.placeholders[this.state.activePlaceholderIndex];
            const activeType = activePlaceholder.type;
            const activeApprover = activePlaceholder.approverName;
            
            // Create composite signature just once for the primary action (optimization: could do usually per placeholder if date changes, 
            // but here date is usually same day. However, placeholder dimensions might differ? 
            // CanvasUtils.createCompositeSignature takes placeholder as arg to fit dimensions. 
            // So we must call it for each placeholder if we want it to fit perfectly or if we rely on placeholder W/H.)
            
            // Actually, we should iterate.

            const newPlaceholders = [...this.state.placeholders];
            const placeholdersToUpdate: number[] = [this.state.activePlaceholderIndex];

            if (this.state.signAll) {
                // Find all OTHER placeholders that match criteria:
                // 1. Same Type (Signature vs Initial)
                // 2. Same Approver (User) - relying on approverName or we should rely on assignment logic?
                //    The logic is: "Sign all MY signature boxes". So generally checked by same user.
                //    Safest is to match 'approverName' or just rely on the fact the user can only click their own placeholders 
                //    (if we had that check). But here let's match Type and Name to be safe.
                //    Also ensure they are not already signed.
                
                newPlaceholders.forEach((p, idx) => {
                    if (idx !== this.state.activePlaceholderIndex &&
                        p.type === activeType && 
                        !p.signatureData && // Only unsigned
                        p.approverName === activeApprover // Match the "group"
                    ) {
                        placeholdersToUpdate.push(idx);
                    }
                });
            }

            this.setState({ isSignatureLoading: true });

            // Apply to all identified placeholders
            for (const idx of placeholdersToUpdate) {
                const targetPlaceholder = newPlaceholders[idx];
                // We generate composite for each because dimensions might vary slightly (unlikely in standard forms but possible)
                // and to be safe.
                const badgeNumberToUse = targetPlaceholder.badgeNumber || "";

                const compositeData = await CanvasUtils.createCompositeSignature(dataToApply, targetPlaceholder, badgeNumberToUse);
                newPlaceholders[idx].signatureData = compositeData;
            }

            this.setState({
                placeholders: newPlaceholders,
                isSignatureLoading: false
            });

            this._closeSignatureDialog();
        }
    };

    private _openApproveDialog = (): void => {
        // Check for missing signatures
        const hasUnsignedPlaceholders = this.state.placeholders.some(p => !p.signatureData);
        if (hasUnsignedPlaceholders) {
            this.setState({ isValidationErrorOpen: true });
            this._scrollToFirstUnsignedPlaceholder();
            return;
        }
        this.setState({ isApproveDialogOpen: true });
    };

    private _closeApproveDialog = (): void => {
        this.setState({ isApproveDialogOpen: false, approveComment: '', approveRemarks: '', approveRemarksError: undefined });
    };

    /**
     * Re-checks the process status right before saving. If the requestor canceled
     * the request while the form was open, shows the blocking dialog and returns true.
     */
    private _blockIfProcessCanceled = async (sp: SPFI, interruptedAction: 'approval' | 'rejection'): Promise<boolean> => {
        if (!this.state.processId) return false;
        const taskId = this.state.activeTaskId;
        if (this._isBatch() && taskId !== undefined) { // Batch: inline notice on the active tab only, no redirect (Req 7.8, 7.9)
            const outcome = await recheckBeforeDecision(sp, this.state.processId, interruptedAction);
            if (!outcome) return false;
            this._applyTabOutcome(taskId, outcome);
            this.setState({ isSaving: false, isApproveDialogOpen: false, isRejectDialogOpen: false });
            return true;
        }

        const cancelInfo = await EsignDataService.getProcessCancelInfo(sp, this.state.processId);
        if (!cancelInfo) return false;

        const dialog = EsignDataService.getCanceledDialogContent(cancelInfo, interruptedAction);
        this.setState({
            isSaving: false,
            isApproveDialogOpen: false,
            isRejectDialogOpen: false,
            isBlockingDialogOpen: true,
            blockingDialogTitle: dialog.title,
            blockingDialogMessage: dialog.message,
            blockingDialogDetails: dialog.details
        });
        return true;
    };

    private _confirmApprove = async (): Promise<void> => {

        if (this.state.isSecretaryOnly || this.state.isCcViewer) {
            return;
        }

        this.setState({ isSaving: true, error: undefined }); // Don't close dialog yet
        try {
            const sp: SPFI = getSP(this.props.context);
            const listId = this.props.context.list.guid.toString();
            const itemId = this._activeTaskId();

            if (!itemId) throw new Error("Item ID invalid");

            // 0. Stop if the request was canceled while the form was open
            if (await this._blockIfProcessCanceled(sp, 'approval')) return;

            // 0b. Optional remark: read where the next line goes; without that, nothing is written
            const remarkText = (this.state.approveRemarks || '').trim();
            const { processId, remarksArea } = this.state;
            let remark: IRemarkWriter | undefined;
            if (remarkText && remarksArea && processId) {
                try {
                    remark = await prepareRemarkWriter(sp, { processId, area: remarksArea, label: this.state.remarksLabel || '', name: this.props.context.pageContext.user.displayName, text: remarkText, processTitle: this.state.processTitle || '' });
                } catch (remarksErr) {
                    console.error("Could not read RemarksData", remarksErr);
                    this.setState({ isSaving: false, approveRemarksError: REMARKS_UNAVAILABLE_MESSAGE });
                    return;
                }
            }

            // 1. Burn Annotations (including signatures and initials for approval), and the remark in the same save
            const hash = await this._burnAnnotations(true, remark && remark.beforeSave);

            // 2. Fetch current user
            const currentUser = await sp.web.currentUser();
            const clientInfo = await this._getClientInfo();

            // 3. Update Item (Current Task)
            await sp.web.lists.getById(listId).items.getById(itemId).update({
                Status: "Approved",
                ResponseData: clientInfo,
                Comments: this.state.approveComment,
                executedByIdId: currentUser.Id
            });

            // NEW: Update Hash in Process List
            if (this.state.processId && hash) {
                try {
                    await sp.web.lists.getByTitle(LIST_PROCESS).items.getById(this.state.processId).update({
                        HashHex: hash
                    });
                } catch (hashErr) {
                    console.warn("Failed to update HashHex in Process List", hashErr);
                }
            }

            // Remember where the next remark goes
            if (processId) await saveRemarkState(sp, processId, remark);

            // 4. Log Activity
            try {
                const fileName = this.state.serverRelativeUrl ? this.state.serverRelativeUrl.split('/').pop() : 'Document';
                const activityText = `Approved ${fileName}`;

                await sp.web.lists.getByTitle(LIST_ACTIVITY_LOG).items.add({
                    Activity: activityText,
                    UserIdId: currentUser.Id,
                    ProcessTitle: this.state.processTitle || "Unknown Process"
                });
            } catch (logErr) {
                console.warn("Failed to log activity:", logErr);
            }

            // Close dialog and show success (batch mode: step dialog or batch summary)
            if (this._isBatch()) this._completeBatchDecision('Approved');
            else this.setState({ isSaving: false, isApproveDialogOpen: false, isSuccessDialogOpen: true, successMessage: "Document has been approved successfully." });

        } catch (err) {
            console.error(err);
            this.setState(prev => ({ ...prev, ...decisionFailedPatch(prev, this._isBatch(), "Failed to approve document.") }));
        }
    };

    private _submitReject = async (): Promise<void> => {

        if (this.state.isSecretaryOnly || this.state.isCcViewer) {
            return;
        }
        // Validation: Comment is mandatory
        if (!this.state.rejectComment || this.state.rejectComment.trim().length === 0) {
            this.setState({ rejectCommentError: "Reason for rejection is required." });
            return;
        }

        this.setState({ isSaving: true, rejectCommentError: '' }); // Don't close dialog yet
        try {
            const sp: SPFI = getSP(this.props.context);
            const listId = this.props.context.list.guid.toString();
            const itemId = this._activeTaskId();

            if (!itemId) throw new Error("Item ID invalid");

            // Stop if the request was canceled while the form was open
            if (await this._blockIfProcessCanceled(sp, 'rejection')) return;

            // CHECK IF ANNOTATIONS EXIST AND BURN THEM (but NOT signatures/initials for rejection)
            const hash = (this.state.paths.length > 0 || this.state.texts.length > 0) ? await this._burnAnnotations(false) : undefined;

            // Fetch current user details to get the ID for the Person field
            const currentUser = await sp.web.currentUser();
            const clientInfo = await this._getClientInfo();

            // Note: For Person columns, use the field name with 'Id' suffix and pass the generic integer ID
            await sp.web.lists.getById(listId).items.getById(itemId).update({
                Status: "Rejected",
                Comments: this.state.rejectComment,
                ResponseData: clientInfo,
                executedByIdId: currentUser.Id
            });

            // NEW: Update Hash in Process List if annotations were burned
            if (this.state.processId && hash) {
                try {
                    await sp.web.lists.getByTitle(LIST_PROCESS).items.getById(this.state.processId).update({
                        HashHex: hash
                    });
                } catch (hashErr) {
                    console.warn("Failed to update HashHex in Process List", hashErr);
                }
            }

            // LOG ACTIVITY
            try {
                const fileName = this.state.serverRelativeUrl ? this.state.serverRelativeUrl.split('/').pop() : 'Document';
                const activityText = `Rejected ${fileName}`;

                await sp.web.lists.getByTitle(LIST_ACTIVITY_LOG).items.add({
                    Activity: activityText,
                    UserIdId: currentUser.Id,
                    ProcessTitle: this.state.processTitle || "Unknown Process"
                });
            } catch (logErr) {
                console.warn("Failed to log activity:", logErr);
            }

            if (this._isBatch()) this._completeBatchDecision('Rejected');
            else this.setState({ isSaving: false, isRejectDialogOpen: false, isSuccessDialogOpen: true, successMessage: "Document has been rejected successfully." });

        } catch (err) {
            console.error(err);
            this.setState(prev => ({ ...prev, ...decisionFailedPatch(prev, this._isBatch(), "Failed to reject document.") }));
        }
    };


    /** Resolves true once the process and task cancel writes succeeded (the Activity Log entry is best effort for this result). */
    private _cancelProcess = async (processId: number, details: string = "Document Hash Mismatch", taskId: number | undefined = this._activeTaskId(),
        processTitle: string | undefined = this.state.processTitle): Promise<boolean> => {
        let canceled = false;
        try {
            const sp: SPFI = getSP(this.props.context);
            const currentUser = await sp.web.currentUser();

            // Update Status in Process List
            const item = sp.web.lists.getByTitle(LIST_PROCESS).items.getById(processId);
            const result = await item.select("FileRef", "FileLeafRef", "FileRef0")<{ FileRef: string, FileLeafRef: string, FileRef0: string }>();

            await item.update({
                Status: "Canceled",
                Notes: `System Canceled: ${details}`
            });

            // Update Status in Current List (Task List)
            const listId = this.props.context.list.guid.toString();
            const itemId = taskId;
            if (itemId) {
                await sp.web.lists.getById(listId).items.getById(itemId).update({
                    Status: "Canceled",
                    Comments: `System Canceled: ${details}`
                });
            }
            canceled = true;

            // Log Activity
            const fileName = result.FileRef ? result.FileRef.split('/').pop() : (this.state.serverRelativeUrl ? this.state.serverRelativeUrl.split('/').pop() : 'Document');
            await sp.web.lists.getByTitle(LIST_ACTIVITY_LOG).items.add({
                Activity: `System Canceled ${details} : ${fileName}`,
                UserIdId: currentUser.Id,
                ProcessTitle: processTitle || "Unknown Process"
            });

        } catch (err) {
            console.error("Failed to cancel process:", err);
        }
        return canceled;
    };

    // --- Drawing Handlers ---

    private _burnAnnotations = async (burnSignatures: boolean = true, beforeSave?: (pdfDoc: PDFDocument) => Promise<void>): Promise<string | undefined> => {
        try {
            if (!this.state.fileUrl) return;

            // 1. Burn Annotations using PdfUtils (Robust Rotation Support)
            const newBlob = await PdfUtils.burnAnnotations(
                this.state.fileUrl,
                this.state.paths,
                this.state.texts,
                this.state.placeholders,
                burnSignatures,
                beforeSave
            );

            // 2. Overwrite File in SharePoint (Cross-Site Compatible)
            if (this.state.serverRelativeUrl) {
                const fileRef = this.state.serverRelativeUrl;
                // Use helper function to determine correct site URL
                const siteUrl = getSiteUrlFromPath(fileRef);

                const targetWeb = Web(siteUrl).using(SPFx(this.props.context));

                // Update Content
                await targetWeb.getFileByServerRelativePath(fileRef).setContent(newBlob);
            }

            // 3. Generate and return Hash
            return await generatePDFHash(newBlob);
        } catch (err) {
            console.error("Error burning annotations:", err);
            throw err;
        }
    };

    // eslint-disable-next-line @rushstack/no-new-null
    private _onSignatureCanvasRef = (canvas: HTMLCanvasElement | null): void => {
        if (!canvas) return;

        if (this._signaturePad) {
            this._signaturePad.off();
        }

        // FIX: Resize canvas to match display size for correct coordinate mapping
        // SignaturePad usage requirement for responsiveness
        const ratio = Math.max(window.devicePixelRatio || 1, 1);
        canvas.width = canvas.offsetWidth * ratio;
        canvas.height = canvas.offsetHeight * ratio;
        canvas.getContext("2d")?.scale(ratio, ratio);

        this._signaturePad = new SignaturePad(canvas, {
            penColor: "blue",
            minWidth: 1,
            maxWidth: 2.5
        });

        this._signaturePad.addEventListener("endStroke", () => {
            if (this._signaturePad && !this._signaturePad.isEmpty()) {
                // We need to trim or handle ratio here if saving? 
                // toDataURL will return the high-res image.
                const data = this._signaturePad.toDataURL('image/png');
                this.setState({ newSignatureData: data });
            } else {
                this.setState({ newSignatureData: undefined });
            }
        });
    };

    // Original annotation drawing handlers (keep these for PDF annotations)
    private _handleDrawStart = (pageNum: number, e: React.MouseEvent<HTMLCanvasElement> | React.TouchEvent<HTMLCanvasElement>): void => {
        if (this.state.annotationMode !== 'pen') return;
        
        // Prevent scrolling on touch devices during drawing
        if ('touches' in e) {
            e.preventDefault();
        }

        const canvas = e.currentTarget;
        const { x, y } = CanvasUtils.getRelativeCoords(e, canvas);

        this._drawingHelper = {
            isDrawing: true,
            currentPath: [{ x, y }],
            x,
            y
        };

        // Start visual feedback immediately on this canvas with selected color/size
        const ctx = canvas.getContext('2d');
        if (ctx) {
            ctx.beginPath();
            ctx.moveTo(x, y);
            ctx.strokeStyle = this.state.penColor;
            ctx.lineWidth = this.state.penSize;
            ctx.lineCap = 'round';
            ctx.lineJoin = 'round';
        }
    };

    private _handleDrawMove = (pageNum: number, e: React.MouseEvent<HTMLCanvasElement> | React.TouchEvent<HTMLCanvasElement>): void => {
        if (!this._drawingHelper.isDrawing || this.state.annotationMode !== 'pen') return;
        
        // Prevent scrolling on touch devices during drawing
        if ('touches' in e) {
            e.preventDefault();
        }

        const canvas = e.currentTarget;
        const { x, y } = CanvasUtils.getRelativeCoords(e, canvas);

        this._drawingHelper.currentPath.push({ x, y });

        const ctx = canvas.getContext('2d');
        if (ctx) {
            ctx.lineTo(x, y);
            ctx.stroke();
        }
    };

    private _handleDrawEnd = (pageNum: number): void => {
        if (!this._drawingHelper.isDrawing) return;

        this._drawingHelper.isDrawing = false;

        // Normalize paths to percentage of CURRENT width/height to be responsive
        const canvas = this._containerRef.current?.querySelector(`canvas[data-page="${pageNum}"]`) as HTMLCanvasElement;
        if (canvas) {
            const width = canvas.width;
            const height = canvas.height;

            const normalizedPoints = this._drawingHelper.currentPath.map(p => ({
                x: p.x / width,
                y: p.y / height
            }));

            // Use current pen color and size from state
            this.setState(prev => ({
                paths: [...prev.paths, {
                    page: pageNum,
                    points: normalizedPoints,
                    color: prev.penColor,
                    thickness: prev.penSize
                }]
            }));
        }
    };

    // --- Signature Pad Handlers ---

    // Manual signature handlers removed in favor of SignaturePad library

    private _clearSignatureCanvas = (): void => {
        if (this._signaturePad) {
            this._signaturePad.clear();
            this.setState({ newSignatureData: undefined });
        }
    };

    // eslint-disable-next-line @rushstack/no-new-null
    private _onCanvasRef = (elem: HTMLCanvasElement | null, pageNum: number): void => {
        if (elem) {
            const rect = elem.getBoundingClientRect();
            if (elem.width !== rect.width || elem.height !== rect.height) {
                elem.width = rect.width;
                elem.height = rect.height;
                CanvasUtils.drawPathsOnCanvas(elem, this.state.paths, pageNum);
            }
        }
    };

    private _handleCanvasClick = (pageNum: number, e: React.MouseEvent<HTMLCanvasElement>): void => {
        if (this.state.annotationMode === 'text') {
            const canvas = e.currentTarget;
            const { x, y } = CanvasUtils.getRelativeCoords(e, canvas);

            // Normalize
            const normalizedX = x / canvas.width;
            const normalizedY = y / canvas.height;

            const newId = Date.now().toString();

            this.setState(prev => ({
                texts: [...prev.texts, {
                    id: newId,
                    page: pageNum,
                    x: normalizedX,
                    y: normalizedY,
                    text: "", // Start empty, user will type
                    color: 'black',
                    size: prev.textSize * (1 / canvas.width) * 100 // Use selected text size, normalized
                }],
                editingTextId: newId
            }));
        }
    };

    // Revised Delete using object removal
    private _deleteText = (t: ITextAnnotation): void => {
        this.setState(prev => ({ texts: prev.texts.filter(item => item !== t) }));
    };

    public render(): React.ReactElement<IInitiateEsignFormProps> {
        const { fileUrl, numPages, loading, error, currentWidth, placeholders, annotationMode, rotation } = this.state;

        // Note: We no longer block scroll at container level for pen mode
        // Scroll prevention is handled at canvas level during active drawing only
        
        // Safe check for mobile - compute once at render
        const isMobile = typeof window !== 'undefined' && window.innerWidth <= 768;
        const containerPadding = isMobile ? 8 : 20;
        
        return (
            <div 
                className={styles.initiateEsignForm} 
                style={{ 
                    padding: containerPadding, 
                    backgroundColor: "#f3f2f1", 
                    minHeight: '100vh'
                    // Removed: overflow, height, touchAction restrictions
                    // Scrolling is now allowed in pen mode; only blocked during active drawing
                }}
            >
                {/* Style Overrides for Form Customizer */}
                <style>{`
            #spLeftNav { display: none !important; }
            div[class^="canvasContent"] { max-width: 100% !important; width: 100% !important; }
            div[class^="mainContent"] { margin-left: 0 !important; }
            .react-pdf__Page__canvas { 
                margin: 0 auto; 
                max-width: 100% !important;
                height: auto !important;
            }
            /* Mobile-specific responsive styles */
            @media (max-width: 768px) {
                .react-pdf__Page { 
                    max-width: 100% !important; 
                    overflow: hidden;
                }
                .react-pdf__Page__canvas {
                    width: 100% !important;
                    height: auto !important;
                }
            }
        `}</style>

                <div 
                    ref={this._containerRef} 
                    style={{ 
                        maxWidth: 1000, 
                        margin: '0 auto', 
                        backgroundColor: 'white', 
                        borderRadius: 4, 
                        boxShadow: '0 2px 4px rgba(0,0,0,0.1)',
                        // Use flexbox for fixed header + scrollable body layout
                        display: 'flex',
                        flexDirection: 'column',
                        height: 'calc(100vh - 40px)', // Full height minus outer padding
                        overflow: 'hidden',
                        // Batch mode: anchor for the saving overlay
                        position: this._isBatch() ? 'relative' : undefined
                    }}
                >
                    {/* Fixed Header Section */}
                    <div style={{ 
                        flexShrink: 0,
                        backgroundColor: 'white', 
                        padding: containerPadding,
                        paddingBottom: 10,
                        borderBottom: '1px solid #e1dfdd'
                    }}>
                        <Stack horizontalAlign="center" verticalAlign="center" className="mb-4">
                            <h2 style={{ margin: 0, color: '#0078d4' }}>Review Document</h2>
                            {this.state.serverRelativeUrl && (
                                <Text variant="medium" styles={{ root: { color: '#605e5c', marginTop: 4, fontWeight: 600 } }}>
                                    {this.state.serverRelativeUrl.split('/').pop()}
                                </Text>
                            )}
                        </Stack>

                        {this._isBatch() && (
                            <BatchTabStrip
                                tabs={this._tabViews()}
                                disabled={this._isTabSwitchDisabled()}
                                onSelect={this._selectTab}
                                closeDisabled={!!this.state.isSaving}
                                onClose={this._closeBatch}
                            />
                        )}

                        <AnnotationToolbar
                            currentMode={annotationMode}
                            onModeChange={this._handleModeChange}
                            onRotate={this._handleRotate}
                            onUndo={this._handleUndo}
                            canUndo={this.state.paths.length > 0}
                            textCount={this.state.texts.length}
                            signedCount={this.state.placeholders.filter(p => p.signatureData).length}
                            totalPlaceholders={this.state.placeholders.length}
                            onClear={this._handleClear}
                            onReject={this._handleReject}
                            onApprove={this._openApproveDialog}
                            onViewLog={this._openLogDialog}
                            disabled={this.state.isSaving || this.state.loading || !!this.state.error}
                            penColor={this.state.penColor}
                            penSize={this.state.penSize}
                            onPenColorChange={(color) => this.setState({ penColor: color })}
                            onPenSizeChange={(size) => this.setState({ penSize: size })}
                            textSize={this.state.textSize}
                            onTextSizeChange={(size) => this.setState({ textSize: size })}
                            isDownloadable={this.state.isDownloadable}
                            onDownload={this._handleDownloadPdf}
                            isSecretaryOnly={this.state.isSecretaryOnly || this.state.isCcViewer}
                            readOnly={this._isActiveReadOnly() || !!this.state.isCcViewer || !!this.state.isTabStatusChecking}
                        />
                    </div>

                    {loading && <div style={{ padding: 20 }}><Spinner size={SpinnerSize.large} label="Loading Document..." /></div>}

                    {/* Batch mode: progress overlay while an approve or reject sequence runs (Req 5.6) */}
                    {this._isBatch() && this.state.isSaving && <BatchSavingOverlay />}

                    {/* Batch mode: inline message of the active tab, replacing its error bar (Req 4.7, 7.4-7.9, 10.2-10.6) */}
                    {this.state.tabNotice && <BatchTabNotice notice={this.state.tabNotice} padding={containerPadding}
                        onRetry={this._recheckTabStatus} disabled={!!this.state.isSaving || !!this.state.isTabStatusChecking} />}

                    {error && !this.state.tabNotice && (
                        <div style={{ padding: containerPadding }}>
                            <MessageBar messageBarType={MessageBarType.error} onDismiss={this.state.isBatchDecisionError ? () => this.setState({ error: undefined, isBatchDecisionError: false }) : undefined}>
                                {error}
                            </MessageBar>
                        </div>
                    )}

                    {/* Scrollable Document Area */}
                    {fileUrl && !loading && (
                        <div 
                            style={{ 
                                flex: 1,
                                overflowY: 'auto',
                                overflowX: 'hidden',
                                padding: containerPadding,
                                backgroundColor: '#f3f2f1',
                                WebkitOverflowScrolling: 'touch'
                            }}
                        >
                            <Document
                                // Batch mode: one Document per tab, so pages and canvases remount on a switch.
                                // In single mode (and for the entry tab when batch mode turns on) the key stays the same.
                                key={`tab_${this._activeTaskId()}`}
                                file={fileUrl}
                                onLoadSuccess={this._onDocumentLoadSuccess}
                                loading={<Spinner label="Rendering PDF..." />}
                                error={<MessageBar messageBarType={MessageBarType.error}>Failed to render PDF.</MessageBar>}
                            >
                                {numPages && Array.from(new Array(numPages), (el, index) => {
                                    const pageNum = index + 1;
                                    const pagePlaceholders = placeholders.filter(p => p.page === pageNum);

                                    return (
                                        <div
                                            key={`page_${pageNum}`}
                                            data-page={pageNum}
                                            className="mb-4"
                                            style={{ 
                                                position: 'relative', 
                                                overflow: 'hidden',
                                                // Visual separation between pages
                                                border: '1px solid #e1dfdd',
                                                borderRadius: 4,
                                                boxShadow: '0 2px 8px rgba(0,0,0,0.15)',
                                                marginBottom: 24,
                                                backgroundColor: '#fff'
                                            }}
                                            onMouseMove={(e) => {
                                                // Global Drag Handler for this page (Mouse)
                                                if (this.state.draggingTextId) {
                                                    const container = e.currentTarget;
                                                    const { x, y } = CanvasUtils.getRelativeCoords(e, container);
                                                    const normalizedX = x / container.clientWidth;
                                                    const normalizedY = y / container.clientHeight;

                                                    this.setState(prev => ({
                                                        texts: prev.texts.map(t =>
                                                            t.id === this.state.draggingTextId
                                                                ? { ...t, x: normalizedX, y: normalizedY }
                                                                : t
                                                        )
                                                    }));
                                                }
                                            }}
                                            onTouchMove={(e) => {
                                                // Global Drag Handler for this page (Touch)
                                                if (this.state.draggingTextId) {
                                                    const container = e.currentTarget;
                                                    const { x, y } = CanvasUtils.getRelativeCoords(e, container);
                                                    const normalizedX = x / container.clientWidth;
                                                    const normalizedY = y / container.clientHeight;

                                                    this.setState(prev => ({
                                                        texts: prev.texts.map(t =>
                                                            t.id === this.state.draggingTextId
                                                                ? { ...t, x: normalizedX, y: normalizedY }
                                                                : t
                                                        )
                                                    }));
                                                } else if (this.state.annotationMode === 'pen' && this._drawingHelper.isDrawing) {
                                                    // Drawing handler is on canvas
                                                }
                                            }}
                                            onMouseUp={() => {
                                                if (this.state.draggingTextId) {
                                                    this.setState({ draggingTextId: undefined });
                                                }
                                            }}
                                            onTouchEnd={() => {
                                                if (this.state.draggingTextId) {
                                                    this.setState({ draggingTextId: undefined });
                                                }
                                            }}
                                            onMouseLeave={() => {
                                                if (this.state.draggingTextId) {
                                                    this.setState({ draggingTextId: undefined });
                                                }
                                            }}
                                        >
                                            {/* Page number indicator */}
                                            <div style={{
                                                position: 'absolute',
                                                top: 8,
                                                right: 8,
                                                backgroundColor: 'rgba(0,0,0,0.6)',
                                                color: 'white',
                                                padding: '2px 8px',
                                                borderRadius: 12,
                                                fontSize: 11,
                                                fontWeight: 600,
                                                zIndex: 50,
                                                pointerEvents: 'none'
                                            }}>
                                                {pageNum} / {numPages}
                                            </div>
                                            <Page
                                                pageNumber={pageNum}
                                                width={currentWidth}
                                                rotate={rotation}
                                                renderTextLayer={false}
                                                renderAnnotationLayer={false}
                                                // Use higher devicePixelRatio for mobile to ensure text is sharp when zoomed
                                                // Mobile gets 3x, Desktop gets native DPR capped at 2
                                                devicePixelRatio={typeof window !== 'undefined' 
                                                    ? (window.innerWidth <= 768 ? 4 : Math.min(window.devicePixelRatio || 1, 2)) 
                                                    : 1}
                                                onLoadSuccess={(page) => {
                                                    // When page loads, we can access its dimensions if needed
                                                    // But we rely on overlay canvas.
                                                }}
                                                // Batch mode: redraw restored pen paths once the remounted page has rendered
                                                onRenderSuccess={this._isBatch() ? () => redrawPageOverlay(this._containerRef.current || undefined, pageNum, this.state.paths) : undefined}
                                            />
                                            {/* CANVAS OVERLAY FOR DRAWING */}
                                            <canvas
                                                data-page={pageNum}
                                                width={currentWidth}
                                                height={currentWidth * 1.414} // Aspect ratio assumption for A4
                                                style={{
                                                    position: 'absolute',
                                                    top: 0,
                                                    left: 0,
                                                    width: '100%',
                                                    height: '100%',
                                                    zIndex: 20,
                                                    cursor: annotationMode === 'pen' ? 'crosshair' : (annotationMode === 'text' ? 'text' : 'default'),
                                                    pointerEvents: (annotationMode === 'pen' || annotationMode === 'text') ? 'auto' : 'none',
                                                    // Touch action: none on canvas only when pen mode to allow drawing without scroll interference
                                                    // The e.preventDefault() in touch handlers also helps but this is more reliable
                                                    touchAction: annotationMode === 'pen' ? 'none' : 'auto'
                                                }}
                                                onMouseDown={(e) => this._handleDrawStart(pageNum, e)}
                                                onMouseMove={(e) => this._handleDrawMove(pageNum, e)}
                                                onMouseUp={() => this._handleDrawEnd(pageNum)}
                                                onMouseLeave={() => this._handleDrawEnd(pageNum)}
                                                onTouchStart={(e) => this._handleDrawStart(pageNum, e)}
                                                onTouchMove={(e) => this._handleDrawMove(pageNum, e)}
                                                onTouchEnd={() => this._handleDrawEnd(pageNum)}
                                                onClick={(e) => this._handleCanvasClick(pageNum, e)}
                                                ref={(el) => this._onCanvasRef(el, pageNum)}
                                            />

                                            {/* RENDER TEXT ANNOTATIONS */}
                                            {this.state.texts.filter(t => t.page === pageNum).map((t, i) => {
                                                const isEditing = this.state.editingTextId === t.id;
                                                const calculatedFontSize = t.size ? (t.size / 100) * currentWidth : 16; /* Base 16px fallback */

                                                return (
                                                    <div key={t.id} style={{
                                                        position: 'absolute',
                                                        left: `${t.x * 100}%`,
                                                        top: `${t.y * 100}%`,
                                                        zIndex: 30,
                                                        pointerEvents: 'auto',
                                                        cursor: isEditing ? 'text' : 'move'
                                                    }}
                                                        onMouseDown={(e) => {
                                                            if (this.state.annotationMode !== 'view' && !isEditing) {
                                                                e.stopPropagation();
                                                                if (e.target !== e.currentTarget && (e.target as HTMLElement).tagName === 'SPAN') return;
                                                                this.setState({ draggingTextId: t.id });
                                                            }
                                                        }}
                                                        onTouchStart={(e) => {
                                                            if (this.state.annotationMode !== 'view' && !isEditing) {
                                                                // e.stopPropagation(); // Usually good to bubble touch unless handling fully
                                                                this.setState({ draggingTextId: t.id });
                                                            }
                                                        }}
                                                        onClick={(e) => {
                                                            e.stopPropagation();
                                                            if (!isEditing && !this.state.draggingTextId) {
                                                                // Entering edit mode on click? Or double click?
                                                                // User said "click drag position ... then fill"
                                                                // Let's allow click to edit if not dragging
                                                                this.setState({ editingTextId: t.id });
                                                            }
                                                        }}
                                                    >
                                                        {isEditing ? (
                                                            <input
                                                                autoFocus
                                                                value={t.text}
                                                                style={{
                                                                    fontSize: `${calculatedFontSize}px`,
                                                                    border: '1px dashed blue',
                                                                    background: 'rgba(255,255,255,0.8)',
                                                                    outline: 'none',
                                                                    minWidth: 50,
                                                                    color: 'black'
                                                                }}
                                                                onChange={(e) => {
                                                                    const val = e.target.value;
                                                                    this.setState(prev => ({
                                                                        texts: prev.texts.map(item => item.id === t.id ? { ...item, text: val } : item)
                                                                    }));
                                                                }}
                                                                onBlur={() => {
                                                                    this.setState({ editingTextId: undefined });
                                                                    if (!t.text.trim()) {
                                                                        // Remove empty text on blur
                                                                        this._deleteText(t);
                                                                    }
                                                                }}
                                                                onKeyDown={(e) => {
                                                                    if (e.key === 'Enter') {
                                                                        this.setState({ editingTextId: undefined });
                                                                    }
                                                                }}
                                                            />
                                                        ) : (
                                                            <div style={{ userSelect: 'none', color: t.color, fontSize: `${calculatedFontSize}px`, whiteSpace: 'nowrap', display: 'flex', alignItems: 'center' }}>
                                                                {t.text || "Type here..."}
                                                                <div
                                                                    className="ms-1 text-danger cursor-pointer"
                                                                    style={{
                                                                        width: 16,
                                                                        height: 16,
                                                                        display: 'flex',
                                                                        justifyContent: 'center',
                                                                        alignItems: 'center',
                                                                        fontSize: 12,
                                                                        lineHeight: 1,
                                                                        cursor: 'pointer',
                                                                        background: 'white',
                                                                        border: '1px solid red',
                                                                        borderRadius: '50%',
                                                                        marginLeft: 4
                                                                    }}
                                                                    onClick={(e) => {
                                                                        e.stopPropagation();
                                                                        this._deleteText(t);
                                                                    }}
                                                                >x</div>
                                                            </div>
                                                        )}
                                                    </div>
                                                );
                                            })}

                                            {/* RENDER PLACEHOLDERS OVERLAY */}
                                            {pagePlaceholders.map((p, idx) => {
                                                const isInitial = p.type === 'initial';
                                                const borderColor = isInitial ? 'rgba(45, 137, 239, 0.8)' : 'rgba(0, 163, 0, 0.8)';
                                                const bgColor = isInitial ? 'rgba(45, 137, 239, 0.1)' : 'rgba(0, 163, 0, 0.1)';
                                                const labelBg = isInitial ? 'rgba(45, 137, 239, 0.8)' : 'rgba(0, 163, 0, 0.8)';

                                                const isLandscape = p.width > p.height;
                                                return (
                                                    <div
                                                        key={`ph_${idx}`}
                                                        onClick={(e) => {
                                                            e.stopPropagation();
                                                            // Find the real index in the global array
                                                            // We can do this by reference or ID if possible, but matching logic works too
                                                            // Since pagePlaceholders is just a filter, we can find the index in state.placeholders
                                                            const globalIndex = this.state.placeholders.indexOf(p);
                                                            this._handlePlaceholderClick(globalIndex).catch(console.error);
                                                        }}
                                                        id={`placeholder-${this.state.placeholders.indexOf(p)}`}
                                                        style={{
                                                            position: 'absolute',
                                                            left: `${p.x * 100}%`,
                                                            top: `${p.y * 100}%`,
                                                            width: `${p.width * 100}%`,
                                                            height: `${p.height * 100}%`,
                                                            border: p.signatureData ? 'none' : `2px dashed ${borderColor}`,
                                                            backgroundColor: p.signatureData ? 'transparent' : bgColor,
                                                            zIndex: 10,
                                                            cursor: 'pointer'
                                                        }}
                                                    >
                                                        {!p.signatureData && (
                                                            <>
                                                                <div
                                                                    style={{
                                                                        position: 'absolute',
                                                                        top: -20,
                                                                        left: -2,
                                                                        backgroundColor: labelBg,
                                                                        color: 'white',
                                                                        fontSize: '10px',
                                                                        padding: '1px 4px',
                                                                        borderRadius: '3px',
                                                                        whiteSpace: 'nowrap'
                                                                    }}
                                                                >
                                                                    {p.approverName}
                                                                </div>
                                                                <div style={{
                                                                    display: 'flex',
                                                                    justifyContent: 'center',
                                                                    alignItems: 'center',
                                                                    width: '100%',
                                                                    height: '100%',
                                                                    color: borderColor,
                                                                    fontWeight: 600,
                                                                    // Responsive font based on container width approx
                                                                    // Since we don't have container queries easily without css, let's use a conservative calc or smaller default
                                                                    fontSize: 'container',
                                                                    // eslint-disable-next-line @typescript-eslint/no-explicit-any
                                                                    containerType: 'size' as any
                                                                }}
                                                                >
                                                                    <div style={{ fontSize: '12cqw', textAlign: 'center' }}>
                                                                        {isInitial ? "Initial Here" : "Sign Here"}
                                                                    </div>
                                                                </div>
                                                            </>
                                                        )}
                                                        {p.signatureData && (
                                                            <img
                                                                src={p.signatureData}
                                                                alt="Signed"
                                                                style={{
                                                                    width: '100%',
                                                                    height: '100%',
                                                                    objectFit: 'contain',
                                                                    ...(isLandscape ? { position: 'absolute', top: 0, left: 0 } : {})
                                                                }}
                                                            />
                                                        )}
                                                    </div>
                                                );
                                            })}
                                        </div>
                                    )
                                })}
                            </Document>
                        </div>
                    )}

                    {/* Specimen Signature Dialog */}
                    {(() => {
                        const idx = this.state.activePlaceholderIndex;
                        const activePlaceholder = (idx !== undefined && idx >= 0) ? this.state.placeholders[idx] : null;
                        const isInitial = activePlaceholder && activePlaceholder.type === 'initial';

                        // Logic to determine if assigned user matches current user due to proxy signing rules
                        // We use legacyPageContext to get the integer User ID of the current user
                        const legacyContext = this.props.context.pageContext.legacyPageContext;
                        const currentSpUserId = legacyContext ? parseInt(legacyContext.userId) : 0;

                        const signingUserId = this.state.signingUserId;

                        // Allow draw if:
                        // 1. No specific signingUserId is set
                        // 2. OR the signingUserId matches the current logged in user's ID
                        const canDraw = !signingUserId || (signingUserId === currentSpUserId);

                        return (
                            <Dialog
                                hidden={!this.state.isSignatureDialogOpen}
                                onDismiss={this._closeSignatureDialog}
                                dialogContentProps={{
                                    type: DialogType.normal,
                                    title: isInitial ? 'Adopt Initial' : 'Adopt Signature'
                                }}
                                modalProps={{
                                    isBlocking: true,
                                    styles: { main: { maxWidth: '900px' } }
                                }}
                            >
                                <Pivot
                                    aria-label="Signature Options"
                                    selectedKey={this.state.signatureDialogTab || 'saved'}
                                    onLinkClick={(item?: PivotItem) => this.setState({ signatureDialogTab: item?.props.itemKey })}
                                >
                                    <PivotItem headerText={isInitial ? "Saved Initial" : "Saved Signature"} itemKey="saved">
                                        <div style={{ textAlign: 'center', padding: 20 }}>
                                            {this.state.isSignatureLoading ? (
                                                <Spinner size={SpinnerSize.large} label="Fetching Specimen Signature..." />
                                            ) : this.state.signatureError ? (
                                                <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center' }}>
                                                    <MessageBar messageBarType={MessageBarType.error}>{this.state.signatureError}</MessageBar>
                                                    {/* Only show switch button if allowed */}
                                                    {canDraw && (
                                                        <DefaultButton
                                                            text="Switch to Draw"
                                                            iconProps={{ iconName: 'EditB' }}
                                                            styles={{ root: { marginTop: 10 } }}
                                                            onClick={() => this.setState({ signatureDialogTab: 'draw' })}
                                                        />
                                                    )}
                                                </div>
                                            ) : (
                                                <div style={{ border: '1px solid #ddd', padding: 10, backgroundColor: '#f9f9f9', minHeight: 100, display: 'flex', alignItems: 'center', justifyContent: 'center' }}>
                                                    {this.state.userSignatureData ? (
                                                        <img
                                                            src={this.state.userSignatureData}
                                                            alt="Signature Specimen"
                                                            style={{ maxWidth: '100%', maxHeight: 200, objectFit: 'contain' }}
                                                        />
                                                    ) : (
                                                        <span>No signature data loaded.</span>
                                                    )}
                                                </div>
                                            )}

                                            {!this.state.isSignatureLoading && !this.state.signatureError && (
                                                <div style={{ marginTop: 10, fontSize: 12, color: '#666' }}>
                                                    This signature will be apply to the document.
                                                </div>
                                            )}

                                            {!this.state.isSignatureLoading && !this.state.signatureError && this.state.userSignatureData && (
                                                <div style={{ marginTop: 15, display: 'flex', justifyContent: 'center' }}>
                                                    <Checkbox
                                                        label={`Sign all my ${isInitial ? 'Initials' : 'Signatures'}`}
                                                        checked={this.state.signAll}
                                                        onChange={(e, checked) => this.setState({ signAll: !!checked })}
                                                    />
                                                </div>
                                            )}
                                        </div>
                                    </PivotItem>

                                    {canDraw && (
                                        <PivotItem headerText="Draw New" itemKey="draw">
                                            <div style={{ padding: '0 10px', textAlign: 'center' }}>
                                                <div style={{ border: '1px dashed #0078d4', display: 'block', position: 'relative', backgroundColor: 'white', maxWidth: '100%', overflow: 'hidden' }}>
                                                    <canvas
                                                        ref={this._onSignatureCanvasRef}
                                                        width={600}
                                                        height={400}
                                                        style={{ display: 'block', width: '100%', height: 'auto', maxWidth: '100%', border: '1px solid #e1dfdd', aspectRatio: '3/2' }}
                                                    />
                                                </div>
                                                <div style={{ marginTop: 15, display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', maxWidth: 600, margin: '15px auto 0' }}>
                                                    <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
                                                        <Checkbox
                                                            label="Save as default (Update Specimen)"
                                                            checked={this.state.saveAsDefault}
                                                            onChange={(e?: React.FormEvent<HTMLElement | HTMLInputElement>, checked?: boolean) => this.setState({ saveAsDefault: !!checked })}
                                                        />
                                                        <Checkbox
                                                            label={`Sign all my ${isInitial ? 'Initials' : 'Signatures'}`}
                                                            checked={this.state.signAll}
                                                            onChange={(e, checked) => this.setState({ signAll: !!checked })}
                                                        />
                                                    </div>
                                                    <DefaultButton text="Clear" iconProps={{ iconName: 'EraseTool' }} onClick={this._clearSignatureCanvas} />
                                                </div>

                                                <div style={{ fontSize: 12, color: '#666', marginTop: 10 }}>
                                                    {this.state.saveAsDefault ? "This will overwrite your existing specimen in SharePoint." : "This will be used for this session only."}
                                                </div>
                                            </div>
                                        </PivotItem>
                                    )}
                                </Pivot>
                                <DialogFooter>
                                    <PrimaryButton
                                        onClick={this._confirmSignature}
                                        text="Sign"
                                        disabled={
                                            this.state.isSignatureLoading ||
                                            (this.state.signatureDialogTab === 'draw' ? !this.state.newSignatureData : (!this.state.userSignatureData || !!this.state.signatureError))
                                        }
                                    />
                                    <DefaultButton onClick={this._closeSignatureDialog} text="Cancel" />
                                </DialogFooter>
                            </Dialog>
                        );
                    })()}

                    {/* Approve Dialog */}
                    <ApproveDialog
                        hidden={!this.state.isApproveDialogOpen}
                        isSaving={!!this.state.isSaving}
                        comment={this.state.approveComment || ''}
                        onCommentChange={(approveComment) => this.setState({ approveComment })}
                        showRemarks={!!this.state.remarksArea}
                        remarksLabel={this.state.remarksLabel}
                        remarks={this.state.approveRemarks || ''}
                        remarksError={this.state.approveRemarksError}
                        onRemarksChange={(approveRemarks) => this.setState({ approveRemarks, approveRemarksError: undefined })}
                        onConfirm={this._confirmApprove}
                        onDismiss={this._closeApproveDialog}
                    />

                    {/* Reject: reason, then "Reject this document?" confirmation */}
                    <RejectDialog
                        open={!!this.state.isRejectDialogOpen}
                        confirmOpen={!!this.state.isRejectConfirmOpen}
                        isSaving={!!this.state.isSaving}
                        fileName={(this.state.serverRelativeUrl || '').split('/').pop() || 'this document'}
                        isBatch={this._isBatch()}
                        reason={this.state.rejectComment || ''}
                        reasonError={this.state.rejectCommentError}
                        onReasonChange={value => this.setState({ rejectComment: value, rejectCommentError: '' })}
                        onRequestConfirm={this._requestRejectConfirm}
                        onConfirm={this._confirmReject}
                        onBack={() => this.setState({ isRejectConfirmOpen: false })}
                        onDismiss={this._closeRejectDialog}
                    />

                    {/* Batch step dialog (Req 5.1) and Success Dialog (batch mode: summary text, Req 5.3) */}
                    <BatchStepDialog hidden={!this.state.isBatchStepDialogOpen} message={this.state.batchStepMessage} onOk={this._closeBatchStepDialog} />
                    <Dialog
                        hidden={!this.state.isSuccessDialogOpen}
                        onDismiss={() => { /* Do nothing, must click Redirect */ }}
                        dialogContentProps={{
                            type: DialogType.normal,
                            title: 'Success',
                            subText: this.state.successMessage
                        }}
                        modalProps={{
                            isBlocking: true,
                            styles: { main: { maxWidth: 450 } }
                        }}
                    >
                        <DialogFooter>
                            <PrimaryButton onClick={() => { this._closeSuccessDialog(); window.location.href = `${TENANT_DOMAIN}/${SITE_REDIRECT}`; }} text="OK" />
                        </DialogFooter>
                    </Dialog>

                    {/* Blocking Access Dialog */}
                    <Dialog
                        hidden={!this.state.isBlockingDialogOpen}
                        onDismiss={() => { /* Do nothing, must click Redirect */ }}
                        dialogContentProps={{
                            type: DialogType.normal,
                            title: this.state.blockingDialogTitle,
                            subText: this.state.blockingDialogMessage,
                            styles: {
                                title: { color: '#a4262c' } // Dark red color for title
                            }
                        }}
                        modalProps={{
                            isBlocking: true,
                            styles: { main: { maxWidth: 450 } }
                        }}
                    >
                        {this.state.blockingDialogDetails && this.state.blockingDialogDetails.length > 0 && (
                            <div style={{ display: 'grid', gridTemplateColumns: 'auto 1fr', gap: '4px 14px', fontSize: 13, backgroundColor: '#f3f2f1', padding: '10px 12px', borderRadius: 2 }}>
                                {this.state.blockingDialogDetails.map(d => (
                                    <React.Fragment key={d.label}>
                                        <span style={{ color: '#605e5c' }}>{d.label}</span>
                                        <span style={{ fontWeight: 600, overflowWrap: 'anywhere' }}>{d.value}</span>
                                    </React.Fragment>
                                ))}
                            </div>
                        )}
                        <DialogFooter>
                            <PrimaryButton
                                text="OK"
                                onClick={() => {
                                    window.location.href = `${TENANT_DOMAIN}/${SITE_REDIRECT}`;
                                }}
                            />
                        </DialogFooter>
                    </Dialog>

                    {/* Validation Error Dialog */}
                    <Dialog
                        hidden={!this.state.isValidationErrorOpen}
                        onDismiss={() => this.setState({ isValidationErrorOpen: false })}
                        dialogContentProps={{
                            type: DialogType.normal,
                            title: 'Incomplete Signature',
                            subText: 'There are unsigned fields, please complete all required signature before approving.',
                            styles: {
                                title: { color: '#d13438' } // Red title
                            }
                        }}
                        modalProps={{
                            isBlocking: true,
                            styles: { main: { maxWidth: 450 } }
                        }}
                    >
                        <DialogFooter>
                            <PrimaryButton
                                text="OK"
                                onClick={() => this.setState({ isValidationErrorOpen: false })}
                                styles={{
                                    root: { backgroundColor: '#d13438', borderColor: '#d13438' },
                                    rootHovered: { backgroundColor: '#a4262c', borderColor: '#a4262c' }
                                }}
                            />
                        </DialogFooter>
                    </Dialog>
                </div>
            </div>
        );
    }

    private _openLogDialog = (): void => {
        const fileRef = this.state.serverRelativeUrl;
        if (!fileRef) {
            console.error("No file ref available for log dialog");
            return;
        }

        const fileName = fileRef.split('/').pop() || "Document";
        const sp = getSP(this.props.context);

        const logDialog = new SignatureLogDialog(fileRef, sp, `Approval Log - ${fileName}`);
        // eslint-disable-next-line @typescript-eslint/no-floating-promises
        logDialog.show();
    }
}
