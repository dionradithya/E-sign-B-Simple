# eSign SPFx (ESignV2)

Electronic signature for PDF documents stored in SharePoint Online. Requestors pick a PDF in a document
library, choose approvers and place signature boxes; approvers review, sign and approve or reject in a
custom task form. Power Automate creates the approver tasks and sends the notifications.

Solution version: **1.9.1.8** (see `config/package-solution.json`).

---

## Features

**Requestor**
- Request a signature on one PDF, or on many PDFs at once as a **batch** (Finance libraries only).
- Choose approvers from the Approval Map, in signing order; show name, date/time and badge number with
  each signature.
- Place initial and signature boxes per page, on all pages, on a page range or on selected pages.
- Optional **Approval Box** (with one-click **auto-fill** of the Finance approvers by role, including a
  Remarks row), free text, QR code and "reviewers can download".
- Cancel a request or a whole batch; **restore** a canceled request, **reopen** a rejected one, and
  **resync** a request that got stuck; **manage approvers** who have not decided yet (change them, or
  remove them on single documents; batch documents can only change approvers).
- Every step asks for confirmation and explains what will happen.

**Approver**
- Review Document form: sign with the saved specimen or draw, pen and text annotations, approval log.
- Approve with an internal comment and an optional **remark printed in the Approval Box**.
- Reject in two steps (reason, then confirmation).
- **Batch tabs**: all documents of a batch waiting for the approver in one screen, one tab per document,
  each decided on its own.
- **Withdraw** their own rejection from My Approval History.

**Tracking and integrity**
- eSign Task List: My Active Requests, My Pending Tasks (with search), Finance batches for CC users,
  My Approval History.
- Document Tracker (by request code or QR code) and Document Integrity Checker (SHA-256 hash).
- Signature Log with a plain-language explanation of every system cancel (what happened, what to
  check, what to do next).

**Batch behaviour (Finance)**
- A batch is sent **all or nothing**: every document is checked and prepared first; if one cannot be
  processed, nothing is sent and the notice lists each problem with its fix.
- Approvers of the next step get their tasks when all documents of the current step are decided.
- Decisions are independent: rejecting one document does not cancel the others.
- A document restored after the batch moved on **catches up** and rejoins the batch at the next open step.

---

## Architecture

| Part | Type | Used by | Role |
| --- | --- | --- | --- |
| `initiateEsign` | ListView Command Set | Requestor, admin | Library buttons: Request Signature, Request Signature (Batch), Signature Log, Canceled Request, Cancel Batch, Restore Request, Resync Request, Manage Approvers |
| `initiateSignature` | Web part (page `RequestSignatures.aspx`) | Requestor | Configure approvers, boxes, approval box, text, QR; send the request |
| `initiateEsignForm` | Form Customizer on the **Tasks** list | Approver | Review, sign, approve or reject; batch tabs |
| `esignTaskList` | Web part | Everyone | Active requests, pending tasks, Finance batches (CC), approval history |
| `documentTrackerEsign` | Web part | Everyone | Status and history by request code or QR |
| `docIntegrityChecker` | Web part | Everyone | Verify a PDF against its stored hash |
| `specimen` | Web part | Everyone | Signature and initial images, badge and phone number, WhatsApp opt-in |
| Power Automate | 3 flows | System | Create tasks, move steps, send emails/reminders (see below) |

The SPFx solution writes the **Approvals Process** item and the approver decisions; the flows create
every task and drive the steps. Both sides communicate through list columns, so the texts and markers
listed under [Contracts between SPFx and the flows](#contracts-between-spfx-and-the-flows) must stay in sync.

---

## Prerequisites

- SharePoint Online tenant with an App Catalog
- **SPFx** 1.22.2, **Node.js** >= 22.14.0 < 23, **PnPjs** 4.x
- Power Automate (SharePoint and Office 365 Outlook connectors)
- PnP PowerShell (to associate the Form Customizer)

---

## Getting started

```bash
git clone <repository-url>
cd E-sign-B-Simple
npm install
npm run serve
```

This project builds with **Heft** (no Gulp).

| Task | Command | Runs |
| --- | --- | --- |
| Serve | `npm run serve` | `heft start --clean` |
| Build (dev) | `npm run build` | `heft build --clean` |
| Build (prod) | `npm run build:ship` | `heft build --clean --production` |
| Package | `npm run package` | production build + `heft package-solution --production` |
| Clean | `npm run clean` | `heft clean` |
| Test | `npm run test` | `heft test --clean` |

To debug the Form Customizer against a live task item, append
`?debug=true&noredir=true&debugManifestsFile=https://localhost:4321/temp/manifests.js&loadSPFX=true`.

---

## Configuration

All environment settings are in **`src/common/constants.ts`**.

| Constant | Meaning |
| --- | --- |
| `TENANT_DOMAIN` | e.g. `https://<tenant>.sharepoint.com` |
| `SITES_ESIGN` | Site holding the eSign lists, e.g. `sites/ESign` |
| `SITE_REDIRECT` | Document site (DMS); also where users return after an action |
| `LIST_FINANCE_PATHS` | Libraries that get Finance features (batch, Cancel Batch, Approval Box) |
| `FIN_CC_ROLE` | Approval Map role whose users see Finance batches read-only |
| `LIST_PROCESS`, `LIST_TASKS`, `LIST_ACTIVITY_LOG`, `LIST_APPROVAL_MAP`, `LIST_ACTIVE_SITES`, `LIST_WHITELIST_WA`, `LIST_BATCH_NOTIFICATIONS`, `DATABASE_SPECIMEN` | List and library names |
| `PAGE_INITIATE_ESIGN` | Page hosting the Request Signature web part |
| `REMARKS_MAX_LENGTH` | Longest approver remark (300) |
| `SYSTEM_CANCEL_PREFIX`, `BATCH_ROLLBACK_NOTE`, `FLOW_NOT_FOUND_NOTE`, `RESTORED_TASK_PREFIX` | Texts shared with the flows (see contracts) |
| `RESTORE_WAIT_MINUTES` | Wait after a cancel/reject before it can be undone (lets the flows finish) |

**eSign admin**: site collection admins and anyone who can manage the eSign site (site owners). Admins
can restore, reopen and resync any request, not only their own.

---

## SharePoint setup

Create these in the eSign site (`SITES_ESIGN`) unless noted. Column names are internal names.

### `Approvals Process` (list)
One item per request.

| Column | Type | Notes |
| --- | --- | --- |
| `Title` | Text | Request code, e.g. `REQ-ESIGN-…` |
| `FileRef0` | Text | Server-relative URL of the PDF |
| `ProcessData` | Multi-line text (plain) | JSON: approvers (`ProcessSignature`), boxes, `RemarksArea` |
| `HashHex` | Text | SHA-256 of the current PDF (updated on every approval) |
| `Status` | Choice | `Processing`, `Approved`, `Rejected`, `Canceled`, `Expired` |
| `Notes` | Multi-line text | Cancel reason, reject reason (see contracts) |
| `Requestor` | Person | |
| `UserNotif` | Multi-line text | Approver emails |
| `isDownloadable` | Text | `true` / `false` |
| `BatchId`, `BatchMode` | Text | Set for batch requests (`BatchMode = AllOrNothing`) |
| `RemarksData` | Multi-line text | Where the next approval-box remark is printed |
| `Rejectedby` | Text | Written by the Approver flow |

### `Tasks` (list)
One item per approver step; the Form Customizer is attached to this list.

| Column | Type | Notes |
| --- | --- | --- |
| `Title` | Text | |
| `ProcessID` | Lookup → Approvals Process | |
| `AssignedTo` | Person (multi) | Approver and their delegates |
| `Secretary` | Person (multi) | Can view, cannot decide |
| `Status` | Choice | `Pending`, `Approved`, `Rejected`, `Canceled`, `Expired` |
| `StepApprover`, `TotalApprover` | Number | |
| `Comments` | Multi-line text | Approver comment, reject reason, `Restored:` marker |
| `ResponseData` | Multi-line text | JSON client info and `decidedOn` (decision time) |
| `executedById` | Person | Who actually decided (delegation) |
| `ReminderSent` | Number | Reminder counter; also touched by Resync/auto-heal |
| `Requestor`, `DocumentID` | Text | Written by the flows |

### `Batch Notifications` (list)
Markers the flows use to send each batch email once: `<BatchId>` (initiate summary sent),
`<BatchId>#S<step>` (step closed), `<BatchId>#DONE` (batch finished). Columns: `Title`, `BatchId`,
`InitiateSent` (Choice Yes/No), `FailedSent` (Choice Yes/No). Duplicates are tolerated: the item with the
lowest ID wins.

### Other lists
| List | Columns |
| --- | --- |
| `Activity Log` | `Activity` (Text), `UserId` (Person), `ProcessTitle` (Text) |
| `Approval Map` | `Title`, `Role` (Text, e.g. `FIN_TREASURY_SIGN`, `FIN_CC`), `Official` (Person), `onBehalf` (Person, multi), `Secretary` (Person, multi) |
| `Active Sites` | `Title` (site URL, e.g. `/sites/DMS`), `statusSites` (Active/Inactive), `allDirectory` (True/False), `directoryContainers` (libraries separated by `;`) |
| `Whitelist WA Notification` | `Email` (Person), `PhoneNumber`, `BadgeNumber`, `Status` (Active/Inactive). The flows read the phone as `Phone_x0020_Number`: keep the internal names consistent |
| `Specimen` (library) | Images named `{UserId}-signature.png` and `{UserId}-initial.png` |

**Document libraries** (DMS): a `SignStatus` (or `Sign Status`) text column shows the current state
(`At <approver>`, `Waiting for batch - next: <approver>`, `Approved`, `Rejected`, `Canceled`). The flow
account needs access to every library it serves.

---

## Power Automate flows

The flow exports are kept outside the repository (they contain tenant addresses). Import them with
**Import package (Legacy) → Update** onto the existing flows.

| Flow | Trigger | Responsibilities |
| --- | --- | --- |
| **Initiate** | Approvals Process item created or modified | New request: grant approvers access to the PDF, create the first task, set SignStatus, send the email (batch: one summary per approver). Canceled request: notify the requestor, cancel the last task |
| **Approver** | Tasks item created or modified | Approved: next task (single) or wait for the batch step; last step completes the request. Rejected: mark the request rejected. Batch step gate: create next-step tasks once a step is decided, catch-up path for documents that rejoin a closed step, summary and final emails. Restored task: SignStatus and notification |
| **Reminder** | Every hour | Daily reminders for pending tasks (batch: one summary per approver), cancel only on a real 404 of the PDF, **auto-heal**: pushes stuck batch documents again. Document IDs listed in the `Reminder_DocID_Dikecualikan` action get per-document reminders instead of the batch summary |

### Contracts between SPFx and the flows

| What | Written by | Read by | Meaning |
| --- | --- | --- | --- |
| `Notes` starting with `System Canceled:` | SPFx, flows | Initiate flow, SPFx | System cancel (system email; Signature Log explains it; may be restorable) |
| `Notes` containing `BatchRollback` | SPFx | Initiate and Approver flows | Batch submit rolled back: no cancel email, not counted as a step decision |
| `Notes` = `Canceled: batch canceled by requestor` | SPFx (Cancel Batch) | Approver flow | Whole batch canceled: no "batch finished" email |
| Task `Comments` starting with `Restored:` | SPFx (restore/withdraw/reopen) | Approver flow | Set SignStatus and notify once, then renamed `Restored (notified):` |
| `ResponseData.decidedOn` | SPFx, Reminder flow | SPFx | Real decision time (Modified changes when a task is touched) |
| `ReminderSent` + 1 on an approved task | SPFx (Resync), Reminder flow (auto-heal) | Approver flow | Re-runs the flow for that approval, which creates a missing next task |

---

## Associating the Form Customizer

```powershell
Connect-PnPOnline -Url "https://<tenant>.sharepoint.com/sites/ESign" -Interactive
Get-PnPContentType -List "Tasks" | Select-Object Name, StringId

$formCustomizerId = "c87d879a-9cb0-467b-81c0-34ce5b484d18"
Set-PnPContentType -List "Tasks" -Identity "Item" `
    -NewFormClientSideComponentId $formCustomizerId `
    -EditFormClientSideComponentId $formCustomizerId `
    -DisplayFormClientSideComponentId $formCustomizerId
```

Opening a task (new, edit or view) should now show the Review Document form.

---

## Deployment

1. Bump the version in `config/package-solution.json` (solution and feature).
2. `npm run package`, then upload `sharepoint/solution/*.sppkg` to the App Catalog and deploy it.
   Re-upload whenever the command set manifest changes (new library buttons).
3. Import the three flows with **Update**.
4. Ask users to refresh (Ctrl+F5).

---

## Troubleshooting

| Symptom | Cause | What to do |
| --- | --- | --- |
| Request is `Processing` but nobody has a task | A flow stopped before creating the next task | Select the file → **Resync Request** (or wait for the Reminder auto-heal, hourly) |
| SignStatus `Waiting for batch - next: …` for a long time | Other documents of the batch are still at that step | Normal; Resync says so. If the rest of the batch is already done, Resync pushes it |
| "Canceled by the system" | Document changed, moved or not accessible | Open the Signature Log for what to check; once the file is back unchanged, **Restore Request** |
| Approver sees "Document Cannot Be Opened" | No access to the PDF or the eSign lists, or the file moved | Check access and location; the request is **not** canceled |
| Library buttons missing | Site/library not active, or old package cached | Check `Active Sites`; redeploy the package and refresh |
| Batch request "Batch file list not found" | Batch page opened in another tab | Start again from the library in the same tab |

---

## Project structure

```
src/
├── common/
│   ├── components/      # Shared UI: ConfirmDialog, BatchNotice, TabCarousel
│   ├── models/          # IEsignState, IBatchTabs
│   ├── services/        # EsignDataService, ApprovalService, WhitelistService, UserService,
│   │                    # RestoreService, ResyncService, ApproverChangeService
│   ├── utils/           # PdfUtils, GridBoxLayout, BatchTabUtils, BatchErrors, CancelReasons,
│   │                    # DecisionTime, PersonMatch, HashHelper, QrCodeHelper, ...
│   ├── constants.ts     # Environment settings and texts shared with the flows
│   └── pnpjsConfig.ts
├── extensions/
│   ├── initiateEsign/       # Command set + dialogs (confirmation, notices, signature log, manage approvers)
│   └── initiateEsignForm/   # Review Document form, batch tabs, approve/reject dialogs, remarks
└── webparts/
    ├── initiateSignature/   # Request Signature page (single and batch)
    ├── esignTaskList/       # Task list, approval history
    ├── documentTrackerEsign/
    ├── docIntegrityChecker/
    └── specimen/
```
