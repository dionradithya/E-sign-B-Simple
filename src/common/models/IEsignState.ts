import { FormDisplayMode } from "@microsoft/sp-core-library";
import { FormCustomizerContext } from "@microsoft/sp-listview-extensibility";
import { IBatchTab, ITabNotice } from "./IBatchTabs";

/**
 * Annotation mode type - re-exported for convenience
 */
export type AnnotationMode = 'view' | 'pen' | 'text';

/**
 * Point coordinates for annotations
 */
export interface IPoint {
    x: number;
    y: number;
}

/**
 * Drawing helper for managing drawing state
 */
export interface IDrawingHelper {
    isDrawing: boolean;
    currentPath: { x: number; y: number }[];
    x: number;
    y: number;
}

/**
 * Path annotation data structure
 */
export interface IPathAnnotation {
    page: number;
    points: IPoint[];
    color: string;
    thickness: number;
}

/**
 * Text annotation data structure
 */
export interface ITextAnnotation {
    id: string;
    page: number;
    x: number;
    y: number;
    text: string;
    color: string;
    size: number;
}

/**
 * Signature placeholder configuration
 */
export interface ISignaturePlaceholder {
    page: number;
    x: number;
    y: number;
    width: number;
    height: number;
    type: 'initial' | 'signature';
    approverName: string;
    signatureData?: string;
    includeName?: boolean;
    includeDate?: boolean;
    includeBadge?: boolean;
    badgeNumber?: string;
}

/**
 * One cell of a grid box: label in the header band and label at the bottom of the cell
 */
export interface IGridBoxCell {
    header: string;
    footer: string;
}

/**
 * Optional grid box (approval stamp: title + table of cells) added by the requestor.
 * Position and size are percentages (0-100) of the visual page.
 */
export interface IGridBox {
    id: string;
    page: number;
    x: number;
    y: number;
    width: number;
    height: number;
    rows: number;
    cols: number;
    title: string;
    /** Values typed on the dotted lines in the title area: left, middle (after the colon) and right */
    fillIns?: [string, string, string];
    cells: IGridBoxCell[];
    /** Adds a "Remarks:" row under the cells where approvers' optional remarks are printed */
    remarks?: boolean;
}

/**
 * Remarks area of an approval box, stored in ProcessData at initiation (RemarksArea).
 * Left/Top/Width/Height are percentages (0-100) of the visual page; FontSize is in PDF points.
 */
export interface IRemarksArea {
    PageNo: number;
    Left: number;
    Top: number;
    Width: number;
    Height: number;
    FontSize: number;
}

/** One approver remark, printed in the remarks area (or on a continuation page when it is full). */
export interface IRemarkEntry {
    label: string;      // approval-box cell of the approver, e.g. "Treasury" ('' when unknown)
    name: string;
    date: string;       // dd/mm/yy
    text: string;
}

/** Where the next remark goes; stored as JSON in the Process list column RemarksData. */
export interface IRemarksState {
    /** Lines used in the approval-box remarks area */
    mainLinesUsed: number;
    /** 1-based number of the current continuation page, once the area is full */
    annexPage?: number;
    annexLinesUsed?: number;
    entries: IRemarkEntry[];
}

/**
 * Props for InitiateEsignForm component
 */
export interface IInitiateEsignFormProps {
    context: FormCustomizerContext;
    displayMode: FormDisplayMode;
    onSave: () => void;
    onClose: () => void;
}

/**
 * State for InitiateEsignForm component
 */
export interface IInitiateEsignFormState {
    fileUrl: string | undefined;
    numPages: number | undefined;
    currentWidth: number;
    loading: boolean;
    error: string | undefined;
    placeholders: ISignaturePlaceholder[];
    
    // Annotation State
    annotationMode: AnnotationMode;
    rotation: number;
    paths: IPathAnnotation[];
    texts: ITextAnnotation[];
    penColor: string;
    penSize: number;
    textSize: number;

    // Reject Dialog State
    isRejectDialogOpen?: boolean;
    /** Second step of reject: "Reject this document?" with the reason, before anything is written */
    isRejectConfirmOpen?: boolean;
    rejectComment?: string;
    rejectCommentError?: string;
    isSuccessDialogOpen?: boolean;

    // Blocking Dialog State
    isBlockingDialogOpen?: boolean;
    blockingDialogTitle?: string;
    blockingDialogMessage?: string;
    blockingDialogDetails?: { label: string; value: string }[];

    isSaving: boolean;
    
    // Signature Dialog State
    isSignatureDialogOpen?: boolean;
    activePlaceholderIndex?: number;
    userSignatureData?: string | undefined;
    isSignatureLoading?: boolean;
    signatureError?: string;
    
    // New Signature Pad State
    signatureDialogTab?: string; // 'saved' | 'draw'
    newSignatureData?: string | undefined; // Data URL of drawn signature
    saveAsDefault?: boolean;
    signAll?: boolean;

    // Text Interaction State
    editingTextId: string | undefined;
    draggingTextId: string | undefined;

    serverRelativeUrl?: string;

    processId?: number;
    processTitle?: string;

    isValidationErrorOpen?: boolean;
    successMessage?: string;
    currentUserId?: string;
    signingUserId?: number;
    signingUserDisplayName?: string;

    isApproveDialogOpen?: boolean;
    approveComment?: string;
    /** Optional remark printed in the approval-box remarks area on approval */
    approveRemarks?: string;
    approveRemarksError?: string;
    /** Remarks area of the request (ProcessData); undefined hides the Remarks field */
    remarksArea?: IRemarksArea;
    /** Approval-box cell of the approver, printed in front of their remark */
    remarksLabel?: string;
    isLogDialogOpen?: boolean;

    // File Not Found Dialog State
    isFileNotFoundDialogOpen?: boolean;
    fileNotFoundProcessId?: number;

    // Download
    isDownloadable?: boolean;

    // Secretary
    isSecretaryOnly?: boolean;

    // FIN_CC viewer: the document is shown view-only (no signing, annotating or decisions)
    isCcViewer?: boolean;

    // Batch approval tabs (all undefined for single documents)
    batchTabs?: IBatchTab[];          // set only when batch mode is on (length > 1)
    activeTaskId?: number;
    batchMode?: string;               // BatchMode of the batch, e.g. 'AllOrNothing'
    isTabStatusChecking?: boolean;    // a returning tab's task and process status is being re-read
    tabNotice?: ITabNotice;           // inline message for the active tab
    isBatchStepDialogOpen?: boolean;
    batchStepMessage?: string;
    isBatchDecisionError?: boolean;   // "{fileName}: the decision was not saved." is shown; tab switching and toolbar wait for its dismissal
}
