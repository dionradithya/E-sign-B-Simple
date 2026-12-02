export const TENANT_DOMAIN = "https://bumiresources.sharepoint.com";
export const SITES_ESIGN = "sites/ESign";
export const LIST_PROCESS = "Approvals Process";
export const LIST_TASKS = "Tasks";
export const LIST_ACTIVITY_LOG = "Activity Log";
export const SITE_REDIRECT = "sites/DMS";
export const LIST_FINANCE_PATH = "/sites/DMS/Finance";
// Single source of truth for "which libraries get Finance-gated features".
// "Corporate Finance" is treated exactly like "Finance" for batch/cancel-batch/approval-box gating.
export const LIST_FINANCE_PATHS = ["/sites/DMS/Finance", "/sites/DMS/Corporate Finance"];
export const DATABASE_SPECIMEN = "Specimen";
export const LIST_APPROVAL_MAP = "Approval Map";
// Approval Map Role code of Finance CC users: they may open Finance batch documents view-only.
export const FIN_CC_ROLE = "FIN_CC";
// Longest approver remark printed in the approval-box Remarks section
export const REMARKS_MAX_LENGTH = 300;
export const LIST_ACTIVE_SITES = "Active Sites";
export const PAGE_INITIATE_ESIGN = "RequestSignatures.aspx";
// Notes written on Approvals Process items. Power Automate reads them, so keep these texts in sync with the flows:
// - Every system cancel starts with "System Canceled:" (the Initiate flow sends the system email and
//   keeps the task comment; the approval form shows "Canceled by System").
// - BATCH_ROLLBACK_NOTE marks requests canceled because the batch submit could not be completed:
//   the Initiate flow skips the cancel email for them (the requestor already saw it on screen).
export const SYSTEM_CANCEL_PREFIX = "System Canceled:";
export const BATCH_ROLLBACK_NOTE = "System Canceled: The batch could not be sent completely (BatchRollback)";
// Notes the Initiate flow writes when the document is not found at the start (older flow versions).
export const FLOW_NOT_FOUND_NOTE = "initiate not found";
// List where the flows mark batch steps as closed ("<BatchId>#S<step>", "<BatchId>#DONE").
export const LIST_BATCH_NOTIFICATIONS = "Batch Notifications";
// Comments of a task brought back by Restore Request / Withdraw Rejection. The Approver flow reads
// this prefix to set the document's SignStatus and send the "back in the queue" emails.
export const RESTORED_TASK_PREFIX = "Restored:";
// Minutes to wait after a cancel or reject before it can be undone, so a flow run still busy with
// that cancel or reject cannot overwrite the restore.
export const RESTORE_WAIT_MINUTES = 2;
export const LIST_WHITELIST_WA = "Whitelist WA Notification";