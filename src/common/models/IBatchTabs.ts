// Batch approval tab models (pure types, no SharePoint/PnPjs/React dependencies)

export type TabStatus = 'Pending' | 'Signed' | 'Approved' | 'Rejected' | 'Canceled' | 'Error';

export interface IBatchInfo { batchId: string; batchMode: string; }

export interface IBatchProcess {
    Id: number;
    Title: string;
    FileRef0: string;
    Status: string;          // 'Processing' | 'Approved' | 'Rejected' | 'Canceled' | ...
    BatchMode?: string;
}

export interface IBatchTaskRow {
    Id: number;              // task id
    Created: string;         // ISO date
    Status: string;
    ProcessId: number;
}

export interface IBatchTab {
    taskId: number;
    processId: number;
    processTitle: string;
    fileRef: string;
    fileName: string;
    position: number;        // 1-based, by process Id ascending
    status: TabStatus;       // from the task status at discovery ('Pending' for a Pending task)
    taskStatus: string;      // raw task status at discovery (Pending, Approved, Rejected, Canceled, ...)
    isDirty: boolean;
}

export interface ITabStatusInput {
    decision?: 'Approved' | 'Rejected';
    processCanceled: boolean;
    reReadTaskStatus?: string;   // set when a re-read found the task not Pending
    loadError: boolean;
    loaded: boolean;
    placeholders: { signatureData?: string }[];
    viewOnly?: boolean;          // FIN_CC viewer: never Signed, the status follows the task
}

/**
 * Per-tab runtime values kept outside React state (InitiateEsignForm._tabMeta).
 * Together with the tab's placeholders they form the input to deriveTabStatus.
 */
export interface ITabRuntime {
    loaded: boolean;              // the tab's document and metadata have been fetched
    initialRotation: number;      // rotation of page 1 when the tab was first loaded
    rotationKnown: boolean;       // initialRotation has been read from the PDF
    decision?: 'Approved' | 'Rejected';
    processCanceled: boolean;
    reReadTaskStatus?: string;    // set when a re-read found the task not Pending
    loadError: boolean;
    viewOnly?: boolean;           // loaded for a FIN_CC viewer: read-only, no status re-read
}

export interface ITabWorkView {
    placeholders: { signatureData?: string }[];
    paths: unknown[];
    texts: unknown[];
    rotation: number;
    initialRotation: number;
}

export interface ITaskStatusSnapshot {
    taskStatus: string;
    processId: number;
    processStatus: string;
    accessError?: { title: string; message: string };   // from validateTaskAccess
}

export interface ITabNotice {
    type: 'canceled' | 'actioned' | 'notFound' | 'error';
    title: string;
    message: string;
    details?: { label: string; value: string }[];
}

export interface IBatchSummary { approved: number; rejected: number; canceled: number; error: number; }

/** Result of batch discovery for the entry task. */
export interface IBatchDiscoveryResult {
    tabs: IBatchTab[];
    batchMode: string;
}

/** View model for a single tab button rendered by BatchTabStrip. */
export interface IBatchTabView {
    taskId: number;
    label: string;           // `${position}. ${fileName}`
    status: TabStatus;
    isActive: boolean;
    isDirty: boolean;
    title: string;           // full file name (tooltip)
    isLoading?: boolean;     // the tab document is loading: a spinner replaces the status pill
}
