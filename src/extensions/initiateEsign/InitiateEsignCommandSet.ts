import { Log } from "@microsoft/sp-core-library";
import {
  BaseListViewCommandSet,
  type Command,
  type IListViewCommandSetExecuteEventParameters,
  type ListViewStateChangedEventArgs,
} from "@microsoft/sp-listview-extensibility";
import { Dialog } from "@microsoft/sp-dialog";
import { getSP } from "../../common/pnpjsConfig";
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import ConfirmationDialog from "./components/ConfirmationDialog";
import SignatureLogDialog from "./components/SignatureLogDialog";
import BatchNoticeDialog from "./components/BatchNoticeDialog";
import { TENANT_DOMAIN, SITES_ESIGN, LIST_PROCESS, LIST_TASKS, LIST_ACTIVE_SITES, PAGE_INITIATE_ESIGN, SITE_REDIRECT } from "../../common/constants";
import { isFinancePath } from "../../common/utils/helper";
import { isSamePerson } from "../../common/utils/PersonMatch";
import { IBatchIssue, explainSpError, storeBatchFileRefs } from "../../common/utils/BatchErrors";
import { RestoreService } from "../../common/services/RestoreService";
import { ResyncService } from "../../common/services/ResyncService";
import { ApproverChangeService } from "../../common/services/ApproverChangeService";
import ManageApproversDialog from "./components/ManageApproversDialog";
import "@pnp/sp/folders";
import "@pnp/sp/files";

interface IActiveSiteConfig {
  Title: string; // Site relative URL/path
  statusSites: string; // "Active" | "Inactive"
  allDirectory: string; // "True" | "False" (Choice)
  directoryContainers: string; // Long text: "Lib1; Lib2"
}

/**
 * If your command set uses the ClientSideComponentProperties JSON input,
 * it will be deserialized into the BaseExtension.properties object.
 * You can define an interface to describe it.
 */
export interface IInitiateEsignCommandSetProperties {
  // This is an example; replace with your own properties
  sampleTextOne: string;
  sampleTextTwo: string;
}

const LOG_SOURCE: string = "InitiateEsignCommandSet";

export default class InitiateEsignCommandSet extends BaseListViewCommandSet<IInitiateEsignCommandSetProperties> {
  private _activeSites: IActiveSiteConfig[] = [];
  /** eSign admin check, done once per page (site owners and site collection admins of the eSign site). */
  private _isEsignAdmin: Promise<boolean> | undefined;

  private _checkEsignAdmin(): Promise<boolean> {
    if (!this._isEsignAdmin) {
      this._isEsignAdmin = RestoreService.isEsignAdmin(getSP(this.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`));
    }
    return this._isEsignAdmin;
  }

  /** Records a cancel done by an eSign admin (not the requestor) in the Activity Log; never fails the cancel. */
  private async _logAdminCancel(sp: SPFI, activity: string, processTitle?: string): Promise<void> {
    try {
      const me = await sp.web.currentUser();
      await RestoreService.logActivity(sp, me.Id, activity, processTitle);
    } catch (err) {
      console.warn(LOG_SOURCE, "Could not log the admin cancel", err);
    }
  }

  public onInit(): Promise<void> {
    Log.info(LOG_SOURCE, "Initialized InitiateEsignCommandSet");

    // // initial state of the command's visibility
    // const compareOneCommand: Command = this.tryGetCommand("COMMAND_1");
    // compareOneCommand.visible = false;

    this.context.listView.listViewStateChangedEvent.add(
      this,
      this._onListViewStateChanged
    );

    // Fetch Active Sites Configuration
    const esignSiteUrl = `${TENANT_DOMAIN}/${SITES_ESIGN}`;
    const spEsign = getSP(this.context, esignSiteUrl);

    return spEsign.web.lists.getByTitle(LIST_ACTIVE_SITES).items
      .select("Title,statusSites,allDirectory,directoryContainers")
      .filter("statusSites eq 'Active'")()
      .then((items: IActiveSiteConfig[]) => {
        this._activeSites = items;

        this._updateCommandVisibility(); // Re-run logic immediately after load
        this.raiseOnChange();
      })
      .catch((err) => {
        console.error(LOG_SOURCE, "Failed to load Active Sites Config", err);
      });
  }

  public onExecute(event: IListViewCommandSetExecuteEventParameters): void {
    switch (event.itemId) {
      case "COMMAND_1": {
        // Prevent execution if still checking
        const command = this.tryGetCommand("COMMAND_1");
        if (command && command.title === "Checking...") {
          return;
        }

        const selectedItem = event.selectedRows[0];
        if (!selectedItem) {
          console.log("Error: No file selected.");
          return;
        }
        const fileRef = selectedItem.getValueByName("FileRef");
        // const webUrl = this.context.pageContext.web.absoluteUrl;
        const webUrlInitiateEsign = `${TENANT_DOMAIN}/${SITES_ESIGN}`;
        const webUrlNow = this.context.pageContext.web.absoluteUrl;

        if (fileRef) {
          // Assuming the page is in the same site's SitePages
          window.location.href = `${webUrlInitiateEsign}/SitePages/${PAGE_INITIATE_ESIGN}?fileRef=${encodeURIComponent(fileRef)}&source=${encodeURIComponent(webUrlNow)}`;
        } else {
          console.error("Could not retrieve file information");
        }
        break;
      }
      case "COMMAND_2": {
        const selectedItem = event.selectedRows[0];
        if (!selectedItem) return;
        const fileRef = selectedItem.getValueByName("FileRef");
        const fileName = selectedItem.getValueByName("FileLeafRef");

        const sp = getSP(this.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);
        const logDialog = new SignatureLogDialog(fileRef, sp, this.context, `Approval Log - ${fileName}`);
        logDialog.show().catch(console.error);
        break;
      }
      case "COMMAND_3": {
        const selectedItem = event.selectedRows[0];
        if (!selectedItem) return;
        const fileRef = selectedItem.getValueByName("FileRef");
        const currentUserEmail = this.context.pageContext.user.email;

        const sp = getSP(this.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);

        Promise.all([
          sp.web.lists.getByTitle(LIST_PROCESS).items
            .select("Id", "Title", "Requestor/EMail", "Requestor/Title", "Requestor/Name", "Status", "BatchId")
            .expand("Requestor")
            .filter(`FileRef0 eq '${fileRef.replace(/'/g, "''")}' and Status eq 'Processing'`)(),
          this._checkEsignAdmin().catch(() => false)
        ])
          // eslint-disable-next-line @typescript-eslint/no-explicit-any
          .then(([items, isAdmin]: [any[], boolean]) => {
            if (items.length > 0) {
              const item = items[0];
              const requestorName = item.Requestor ? item.Requestor.Title : "Unknown";
              const isRequestor = isSamePerson(item.Requestor, currentUserEmail, this.context.pageContext.user.loginName);

              if (isRequestor || isAdmin) {

                const fileName = selectedItem.getValueByName("FileLeafRef");
                const inBatch = !!(item.BatchId || "").trim();
                const asAdmin = !isRequestor;

                const confirmDialog = new ConfirmationDialog(
                  inBatch
                    ? `Are you sure you want to cancel the signature request for "${fileName}"${item.Title ? ` (${item.Title})` : ""}? Only this document is canceled, not the rest of its batch.`
                    : `Are you sure you want to cancel the signature request for "${fileName}"${item.Title ? ` (${item.Title})` : ""}?`,
                  inBatch ? "Cancel this document only?" : "Cancel signature request?",
                  {
                    consequences: [
                      ...(asAdmin ? [`You are canceling as eSign admin. The requestor is ${requestorName}.`] : []),
                      "The request stops for all approvers, and their pending tasks are canceled.",
                      ...(inBatch
                        ? ["This document is part of a batch. Only this document is canceled; the other documents of the batch continue to the next approver. To stop the whole batch, use Cancel Batch."]
                        : []),
                      "Signatures already added stay on the document.",
                      "To get this document signed again, you must send a new request.",
                      "This cannot be undone."
                    ],
                    confirmText: inBatch ? "Yes, cancel this document" : "Yes, cancel request",
                    cancelText: "No, keep it"
                  }
                );

                confirmDialog.show().then(() => {
                  if (confirmDialog.isConfirmed) {
                    // Update to Canceled
                    sp.web.lists.getByTitle(LIST_PROCESS).items.getById(item.Id).update({
                      Status: "Canceled"
                    }).then(() => this._cancelPendingTasks(sp, item.Id))
                      .then(() => (asAdmin ? this._logAdminCancel(sp, "Request Canceled by Admin", item.Title) : undefined))
                      .then(() => {
                      Dialog.alert("Requests successfully canceled.").then(() => {
                        window.location.reload();
                      }).catch(console.error);
                    }).catch((err) => {
                      console.error(err);
                      Dialog.alert("Failed to cancel request.").catch(console.error);
                    });
                  }
                }).catch(console.error);
              } else {
                Dialog.alert(`You are not authorized to cancel this request. Current Requestor is: ${requestorName}`).catch(console.error);
              }
            } else {
              Dialog.alert("No active workflow found to cancel.").catch(console.error);
            }
          }).catch(err => {
            console.error(err);
            Dialog.alert("Error checking workflow status.").catch(console.error);
          });
        break;
      }
      case "COMMAND_BATCH": {
        const selectedRows = event.selectedRows ?? [];
        if (selectedRows.length === 0) {
          console.log("Error: No file selected.");
          return;
        }

        // Read against the DMS site where the Finance library lives.
        const sp = getSP(this.context, `${TENANT_DOMAIN}/${SITE_REDIRECT}`);

        const isPdfLeaf = (leafRef: string): boolean =>
          !!leafRef && leafRef.toLowerCase().endsWith(".pdf");

        const isFolderRow = (row: typeof selectedRows[number]): boolean => {
          const fsObjType = row.getValueByName("FSObjType");
          if (fsObjType !== undefined && fsObjType !== null && `${fsObjType}` !== "") {
            return `${fsObjType}` === "1";
          }
          const leafRef: string = row.getValueByName("FileLeafRef") || "";
          return leafRef.length > 0 && leafRef.indexOf(".") === -1;
        };

        // Collect FileRefs from directly selected PDF files, and expand selected folders into their PDFs.
        // Folders that cannot be read are reported (never skipped silently), each with its cause and fix.
        const collectFileRefs = async (): Promise<{ refs: string[]; folderIssues: IBatchIssue[]; skippedFiles: number; foldersRead: number }> => {
          const refs: string[] = [];
          const folderIssues: IBatchIssue[] = [];
          let skippedFiles = 0;
          let foldersRead = 0;

          for (const row of selectedRows) {
            const leafRef: string = row.getValueByName("FileLeafRef") || "";
            const fileRef: string = row.getValueByName("FileRef") || "";

            if (isFolderRow(row)) {
              if (!fileRef) continue;
              try {
                const files = await sp.web.getFolderByServerRelativePath(fileRef).files();
                foldersRead++;
                for (const f of files as { Name: string; ServerRelativeUrl: string }[]) {
                  if (isPdfLeaf(f.Name) && f.ServerRelativeUrl) {
                    refs.push(f.ServerRelativeUrl);
                  } else {
                    skippedFiles++;
                  }
                }
              } catch (e) {
                console.error(LOG_SOURCE, "Failed to enumerate folder PDFs", fileRef, e);
                const why = explainSpError(e, "folder");
                folderIssues.push({ name: leafRef || fileRef, cause: why.cause, solution: why.solution });
              }
            } else if (isPdfLeaf(leafRef) && fileRef) {
              refs.push(fileRef);
            } else {
              skippedFiles++;
            }
          }

          // Deduplicate.
          return { refs: Array.from(new Set(refs)), folderIssues, skippedFiles, foldersRead };
        };

        collectFileRefs().then(({ refs: fileRefs, folderIssues, skippedFiles, foldersRead }) => {
          if (folderIssues.length > 0) {
            new BatchNoticeDialog({
              title: "Some folders could not be read",
              summary: `${folderIssues.length} of the selected folders could not be opened, so their PDFs cannot be added to the batch. No request has been created.`,
              issues: folderIssues,
              steps: [
                "Fix the cause shown for each folder.",
                "Select the files or folders again and click Request Signature (Batch).",
                "Or leave those folders out of the selection to continue with the others."
              ]
            }).show().catch(console.error);
            return;
          }

          if (fileRefs.length === 0) {
            new BatchNoticeDialog({
              title: "No PDF files to send",
              summary: skippedFiles > 0
                ? `The selection has ${skippedFiles} file(s), but none of them is a PDF. Only PDF files can be signed.`
                : foldersRead > 0
                  ? "The selected folder has no PDF files directly inside it."
                  : "The selection has no PDF files.",
              steps: [
                "Only PDF files placed directly in the selected folder are added. Files in sub-folders are not included: open the sub-folder and select it, or select its PDFs.",
                "Convert Word, Excel or image files to PDF first, then upload the PDF to the library.",
                "Select the PDFs again and click Request Signature (Batch)."
              ]
            }).show().catch(console.error);
            return;
          }

          // Note: even exactly 1 PDF proceeds here as a 1-document batch; COMMAND_1
          // only triggers for a single directly-selected PDF, not for folder expansion.
          // The file list goes through sessionStorage (no size limit); the URL only carries its key.
          // Without sessionStorage (blocked by browser settings) it falls back to the URL list.
          const webUrlInitiateEsign = `${TENANT_DOMAIN}/${SITES_ESIGN}`;
          const webUrlNow = this.context.pageContext.web.absoluteUrl;
          const batchKey = storeBatchFileRefs(fileRefs);
          const listParam = batchKey
            ? `batchKey=${encodeURIComponent(batchKey)}`
            : `fileRefs=${encodeURIComponent(JSON.stringify(fileRefs))}`;
          window.location.href = `${webUrlInitiateEsign}/SitePages/${PAGE_INITIATE_ESIGN}?${listParam}&source=${encodeURIComponent(webUrlNow)}`;
        }).catch((err) => {
          console.error(LOG_SOURCE, "Failed to build batch file list", err);
          const why = explainSpError(err, "selection");
          new BatchNoticeDialog({
            title: "Batch request could not be prepared",
            summary: `The selected files could not be collected. ${why.cause} No request has been created.`,
            steps: [why.solution, "Select the files again and click Request Signature (Batch)."],
            detail: why.detail
          }).show().catch(console.error);
        });
        break;
      }
      case "COMMAND_RESYNC": {
        const selectedItem = event.selectedRows[0];
        if (!selectedItem) return;
        const fileRef: string = selectedItem.getValueByName("FileRef");
        const fileName: string = selectedItem.getValueByName("FileLeafRef");
        const user = this.context.pageContext.user;
        const spEsign = getSP(this.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);

        this._checkEsignAdmin()
          .then((isAdmin) => ResyncService.checkResync(spEsign, fileRef, user.email || "", isAdmin))
          .then(async (check) => {
            if (!check.ok) {
              await new BatchNoticeDialog({
                title: check.waitingFor ? "No resync needed" : "Request cannot be resynced",
                summary: check.waitingFor ? "This request is moving normally." : "The request cannot be pushed again right now.",
                issues: check.issue ? [check.issue] : undefined
              }).show();
              return;
            }
            const confirm = new ConfirmationDialog(
              `Are you sure you want to push the request for "${fileName}"${check.processTitle ? ` (${check.processTitle})` : ""} again?`,
              "Resync this request?",
              {
                consequences: [
                  `The request is active but nobody has a task: step ${check.step} of ${check.totalSteps} was approved by ${check.approverName}, and the next task was not created.`,
                  check.step === check.totalSteps
                    ? "The approval flow re-checks the last step and completes the request."
                    : `The approval flow re-checks step ${check.step} and creates the task for the next approver${check.inBatch ? " (the document catches up with its batch)" : ""}, with the usual email.`,
                  "Nothing is signed or approved again. If the next task already exists, nothing changes.",
                  "The next task normally appears within a few minutes. This is recorded in the Activity Log."
                ],
                confirmText: "Yes, resync",
                cancelText: "No",
                danger: false
              }
            );
            await confirm.show();
            if (!confirm.isConfirmed) return;
            const currentUser = await spEsign.web.currentUser();
            await ResyncService.resync(spEsign, check, currentUser.Id);
            await Dialog.alert("Resync started. Refresh the library in a few minutes: the next approver's task should be there.");
          })
          .catch(async (err) => {
            console.error(LOG_SOURCE, "Resync failed", err);
            const why = explainSpError(err, "request");
            await new BatchNoticeDialog({
              title: "Request could not be resynced",
              summary: `Nothing was changed. ${why.cause}`,
              steps: [why.solution, "If you are not allowed to edit the Tasks list, ask an eSign admin to resync it."],
              detail: why.detail
            }).show();
          });
        break;
      }
      case "COMMAND_APPROVERS": {
        const selectedItem = event.selectedRows[0];
        if (!selectedItem) return;
        const fileRef: string = selectedItem.getValueByName("FileRef");
        const fileName: string = selectedItem.getValueByName("FileLeafRef");
        const user = this.context.pageContext.user;
        const spEsign = getSP(this.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);
        this._checkEsignAdmin()
          .then(async (isAdmin) => {
            const dialog = new ManageApproversDialog({ sp: spEsign, fileRef, fileName, userEmail: user.email || "", userName: user.displayName, isAdmin });
            await dialog.show();
            if (dialog.changed) window.location.reload();
          })
          .catch((err) => console.error(LOG_SOURCE, "Manage Approvers failed", err));
        break;
      }
      case "COMMAND_RESTORE": {
        const selectedItem = event.selectedRows[0];
        if (!selectedItem) return;
        const fileRef: string = selectedItem.getValueByName("FileRef");
        const fileName: string = selectedItem.getValueByName("FileLeafRef");
        const user = this.context.pageContext.user;
        const spEsign = getSP(this.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);

        this._checkEsignAdmin()
          .then((isAdmin) => RestoreService.checkRestoreRequest(spEsign, fileRef, user.email || "", this.context, isAdmin))
          .then(async (check) => {
          if (!check.ok) {
            await new BatchNoticeDialog({
              title: "Request cannot be restored",
              summary: "The request cannot be brought back right now.",
              issues: check.issue ? [check.issue] : undefined
            }).show();
            return;
          }
          const code = check.processTitle ? ` (${check.processTitle})` : "";
          const reopen = check.kind === "reopen";
          const confirm = new ConfirmationDialog(
            reopen
              ? `Are you sure you want to reopen the rejected request for "${fileName}"${code} and send it back to ${check.approverName} to decide again?`
              : `Are you sure you want to restore the canceled request for "${fileName}"${code}?`,
            reopen ? "Reopen this rejected request?" : "Restore this request?",
            {
              consequences: [
                reopen
                  ? `The request becomes active again at step ${check.step}. ${check.approverName} gets a new task and an email, and decides again.`
                  : `The request becomes active again at step ${check.step}, and the approver's task is back in their Pending Tasks.`,
                ...(check.systemReason
                  ? [`This request was stopped by the system (${check.systemReason}). The file is now back in place and unchanged, so it continues where it stopped; earlier approvals are kept.`]
                  : []),
                ...(check.inBatch
                  ? [check.catchUp
                    ? `The rest of the batch has already moved past step ${check.step}. This document stays in the same batch and catches up: once step ${check.step} is decided, it moves on by itself and rejoins the batch at the next step that is still open (or finishes on its own if the batch is done).`
                    : "The document rejoins its batch; the batch waits for this decision before moving on."]
                  : []),
                ...(reopen ? ["The rejection and its reason stay in the history. Consider telling the approver what changed."] : []),
                "Signatures already added stay as they are; nothing is signed again.",
                check.actor === "admin"
                  ? "You are doing this as eSign admin, not as the requestor. It is recorded in the Activity Log under your name."
                  : "This is recorded in the Activity Log."
              ],
              confirmText: reopen ? "Yes, reopen" : "Yes, restore",
              cancelText: "No",
              danger: false
            }
          );
          await confirm.show();
          if (!confirm.isConfirmed) return;
          const currentUser = await spEsign.web.currentUser();
          if (reopen) {
            await RestoreService.withdrawRejection(spEsign, check, user.displayName, currentUser.Id);
            await Dialog.alert(`The request was reopened. ${check.approverName} will see a new task in a moment.`);
          } else {
            await RestoreService.restoreRequest(spEsign, check, user.displayName, currentUser.Id);
            await Dialog.alert("The request was restored. The approver will see the task again in a moment.");
          }
          window.location.reload();
        }).catch(async (err) => {
          console.error(LOG_SOURCE, "Restore failed", err);
          const why = explainSpError(err, "request");
          await new BatchNoticeDialog({
            title: "Request could not be restored",
            summary: `Nothing was changed. ${why.cause}`,
            steps: [why.solution],
            detail: why.detail
          }).show();
        });
        break;
      }
      case "COMMAND_CANCEL_BATCH": {
        const selectedItem = event.selectedRows[0];
        if (!selectedItem) return;
        const fileRef = selectedItem.getValueByName("FileRef");
        const currentUserEmail = this.context.pageContext.user.email;

        const sp = getSP(this.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);

        Promise.all([
          sp.web.lists.getByTitle(LIST_PROCESS).items
            .select("Id", "Title", "Requestor/EMail", "Requestor/Title", "Requestor/Name", "Status", "BatchId")
            .expand("Requestor")
            .filter(`FileRef0 eq '${fileRef.replace(/'/g, "''")}' and Status eq 'Processing'`)(),
          this._checkEsignAdmin().catch(() => false)
        ])
          // eslint-disable-next-line @typescript-eslint/no-explicit-any
          .then(([items, isAdmin]: [any[], boolean]) => {
            if (items.length === 0) {
              Dialog.alert("No active workflow found to cancel.").catch(console.error);
              return;
            }

            const item = items[0];
            const requestorName = item.Requestor ? item.Requestor.Title : "Unknown";
            const isRequestor = isSamePerson(item.Requestor, currentUserEmail, this.context.pageContext.user.loginName);
            const asAdmin = !isRequestor && isAdmin;

            if (!isRequestor && !isAdmin) {
              Dialog.alert(`You are not authorized to cancel this request. Current Requestor is: ${requestorName}`).catch(console.error);
              return;
            }

            const batchId: string = item.BatchId ? item.BatchId : "";
            if (!batchId) {
              Dialog.alert("No active workflow found to cancel.").catch(console.error);
              return;
            }

            // Count every Processing process sharing this BatchId.
            sp.web.lists.getByTitle(LIST_PROCESS).items
              .select("Id")
              .filter(`BatchId eq '${batchId.replace(/'/g, "''")}' and Status eq 'Processing'`)()
              // eslint-disable-next-line @typescript-eslint/no-explicit-any
              .then((siblings: any[]) => {
                const n = siblings.length;

                const confirmDialog = new ConfirmationDialog(
                  `This document is part of a batch with ${n} active document(s). Are you sure you want to cancel ALL of them, not only this file?`,
                  "Cancel the whole batch?",
                  {
                    consequences: [
                      ...(asAdmin ? [`You are canceling as eSign admin. The requestor is ${requestorName}.`] : []),
                      `All ${n} document(s) in the batch stop, and every approver's pending task is canceled.`,
                      "Signatures already added stay on the documents.",
                      "To cancel only this document, choose No and use Canceled Request instead.",
                      "This cannot be undone."
                    ],
                    confirmText: `Yes, cancel ${n} document(s)`,
                    cancelText: "No, keep them"
                  }
                );

                confirmDialog.show().then(() => {
                  if (!confirmDialog.isConfirmed) return;

                  // Cancel each sibling defensively: log and continue on failure,
                  // and retry without Notes when the Notes column is missing.
                  const cancelAll = async (): Promise<void> => {
                    for (const sibling of siblings) {
                      try {
                        try {
                          await sp.web.lists.getByTitle(LIST_PROCESS).items.getById(sibling.Id).update({
                            Status: "Canceled",
                            Notes: asAdmin ? "Canceled: batch canceled by eSign admin" : "Canceled: batch canceled by requestor"
                          });
                        } catch (updateErr) {
                          console.warn(LOG_SOURCE, "Update with Notes failed, retrying without Notes", sibling.Id, updateErr);
                          await sp.web.lists.getByTitle(LIST_PROCESS).items.getById(sibling.Id).update({
                            Status: "Canceled"
                          });
                        }
                        await this._cancelPendingTasks(sp, sibling.Id);
                      } catch (e) {
                        console.error(LOG_SOURCE, "Failed to cancel batch process", sibling.Id, e);
                      }
                    }
                  };

                  cancelAll()
                    .then(() => (asAdmin ? this._logAdminCancel(sp, `Batch Canceled by Admin (${n} document(s))`, item.Title) : undefined))
                    .then(() => {
                    Dialog.alert("Batch successfully canceled.").then(() => {
                      window.location.reload();
                    }).catch(console.error);
                  }).catch((err) => {
                    console.error(LOG_SOURCE, "Failed to cancel batch", err);
                    Dialog.alert("Failed to cancel batch.").catch(console.error);
                  });
                }).catch(console.error);
              }).catch((err) => {
                console.error(LOG_SOURCE, "Failed to count batch processes", err);
                Dialog.alert("Error checking workflow status.").catch(console.error);
              });
          }).catch(err => {
            console.error(err);
            Dialog.alert("Error checking workflow status.").catch(console.error);
          });
        break;
      }
      default:
        throw new Error("Unknown command");
    }
  }

  private _onListViewStateChanged = (
    args: ListViewStateChangedEventArgs
  ): void => {
    Log.info(LOG_SOURCE, "List view state changed");
    this._updateCommandVisibility();
  };

  private _updateCommandVisibility(): void {
    const compareOneCommand: Command = this.tryGetCommand("COMMAND_1");
    const compareTwoCommand: Command = this.tryGetCommand("COMMAND_2");
    const compareThreeCommand: Command = this.tryGetCommand("COMMAND_3");
    const isSelectedRowCount = this.context.listView.selectedRows?.length ?? 0;
    const selectedRow = this.context.listView.selectedRows![0];
    const fileName = selectedRow ? selectedRow.getValueByName("FileLeafRef") : "";
    const listTitle = this.context.pageContext.list?.title || "";

    // Show only if:
    // 1. Matches "Active Sites" configuration
    // 2. 1 item is selected
    // 3. It is a PDF

    let isAllowedLocation = false;
    const currentWebUrl = this.context.pageContext.web.serverRelativeUrl.toLowerCase();
    const currentListTitleLower = listTitle.toLowerCase();

    // Normalization Logic
    // If starts with /sites/, take 2 segments. Else take 1 segment.
    const urlParts = currentWebUrl.split('/').filter(p => p);
    let siteUrlMatches = "";
    if (urlParts.length > 0 && urlParts[0] === "sites") {
      siteUrlMatches = "/" + urlParts.slice(0, 2).join("/");
    } else if (urlParts.length > 0) {
      siteUrlMatches = "/" + urlParts[0];
    }

    for (const siteConfig of this._activeSites) {
      // Rule 1: Site Match
      // Compare normalized URL with Config Title (case-insensitive)
      if (siteUrlMatches === siteConfig.Title.toLowerCase()) {

        // Rule 2: All Directory
        // Since it is a Choice column (Option), the value is a string "True" or "False"
        if (siteConfig.allDirectory === "True") {
          isAllowedLocation = true;
          break;
        }

        // Rule 3: Directory Containers
        if (siteConfig.allDirectory === "False" && siteConfig.directoryContainers) {
          const allowedLibs = siteConfig.directoryContainers.split(';').map(s => s.trim().toLowerCase()).filter(s => s);

          // Check if currentListTitle contains ANY of the allowedLib strings
          const isMatch = allowedLibs.some(lib => currentListTitleLower.includes(lib));

          if (isMatch) {
            isAllowedLocation = true;
            break;
          }
        }
      }
    }

    const shouldShow =
      isAllowedLocation &&
      isSelectedRowCount === 1 &&
      fileName &&
      fileName.toLowerCase().endsWith(".pdf");

    // Initially show commands if conditions met
    if (shouldShow) {
      // 1. Show "Checking..." state using Command 1
      if (compareOneCommand) {
        compareOneCommand.visible = true;
        compareOneCommand.title = "Checking...";
        // Use a spinner icon if possible. Since we can't easily use Fabric names in CommandSet without hacking,
        // we'll stick to text or use a generic 'sync' base64 if we had one.
        // For now, text "Checking..." is the clearest indicator.
        // Optional: We could set a temporary icon if we had a data URI for a spinner.
      }
      if (compareTwoCommand) compareTwoCommand.visible = true;
      if (compareThreeCommand) compareThreeCommand.visible = false;

      this.raiseOnChange();

      // 2. Perform Async Check
      const fileRef = selectedRow.getValueByName("FileRef");
      const restoreCommand: Command = this.tryGetCommand("COMMAND_RESTORE");
      if (restoreCommand) restoreCommand.visible = false;
      const resyncCommand: Command = this.tryGetCommand("COMMAND_RESYNC");
      if (resyncCommand) resyncCommand.visible = false;
      const approversCommand: Command = this.tryGetCommand("COMMAND_APPROVERS");
      if (approversCommand) approversCommand.visible = false;
      this._checkExistingWorkflow(fileRef).then((exists) => {
        if (exists) {
          // Workflow exists: Hide Request (Cmd 1), Show Cancel (Cmd 3)
          if (compareOneCommand) compareOneCommand.visible = false;
          if (compareThreeCommand) compareThreeCommand.visible = true;
          // Resync Request: active request with no Pending task (stuck), for its requestor or an admin
          if (resyncCommand) {
            const spEsign = getSP(this.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);
            this._checkEsignAdmin()
              .then((isAdmin) => ResyncService.canShowResync(spEsign, fileRef, this.context.pageContext.user.email || "", isAdmin))
              .then((show) => { resyncCommand.visible = show; this.raiseOnChange(); })
              .catch((err) => console.warn(LOG_SOURCE, "Resync check failed", err));
          }
          // Manage Approvers: active request, for its requestor or an admin
          if (approversCommand) {
            const spEsign = getSP(this.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);
            this._checkEsignAdmin()
              .then((isAdmin) => ApproverChangeService.canShow(spEsign, fileRef, this.context.pageContext.user.email || "", isAdmin))
              .then((show) => { approversCommand.visible = show; this.raiseOnChange(); })
              .catch((err) => console.warn(LOG_SOURCE, "Manage Approvers check failed", err));
          }
        } else {
          // No workflow: Show Request (Cmd 1), Hide Cancel (Cmd 3)
          if (compareOneCommand) {
            compareOneCommand.visible = true;
            compareOneCommand.title = "Request Signature"; // Restore Title
          }
          if (compareThreeCommand) compareThreeCommand.visible = false;
          // Restore Request: only when the latest request was canceled by this requestor
          if (restoreCommand) {
            const spEsign = getSP(this.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);
            this._checkEsignAdmin()
              .then((isAdmin) => RestoreService.canShowRestore(spEsign, fileRef, this.context.pageContext.user.email || "", isAdmin))
              .then((show) => { restoreCommand.visible = show; this.raiseOnChange(); })
              .catch((err) => console.warn(LOG_SOURCE, "Restore check failed", err));
          }
        }
        this.raiseOnChange();
      }).catch((error) => {
        console.error("Error checking existing workflow:", error);
        // Fallback: Show Request button on error
        if (compareOneCommand) {
          compareOneCommand.visible = true;
          compareOneCommand.title = "Request Signature";
        }
        this.raiseOnChange();
      });
    } else {
      // Hide all if selection invalid
      if (compareOneCommand) compareOneCommand.visible = false;
      if (compareTwoCommand) compareTwoCommand.visible = false;
      if (compareThreeCommand) compareThreeCommand.visible = false;
      const restoreCommand: Command = this.tryGetCommand("COMMAND_RESTORE");
      if (restoreCommand) restoreCommand.visible = false;
      const resyncCommand: Command = this.tryGetCommand("COMMAND_RESYNC");
      if (resyncCommand) resyncCommand.visible = false;
      const approversCommand: Command = this.tryGetCommand("COMMAND_APPROVERS");
      if (approversCommand) approversCommand.visible = false;
      this.raiseOnChange();
    }

    // COMMAND_BATCH visibility (Finance library only). This is independent of the
    // COMMAND_1/2/3 logic above and must not alter it.
    const compareBatchCommand: Command = this.tryGetCommand("COMMAND_BATCH");
    if (compareBatchCommand) {
      // Finance-library detection.
      // NOTE: "Finance" is a document LIBRARY under the "/sites/DMS" site, NOT a site.
      // So web.serverRelativeUrl is "/sites/DMS" and will NEVER contain "/sites/DMS/Finance".
      // We must look at the current LIST/FOLDER path instead. We check, via the shared
      // isFinancePath helper, whether the current list root folder OR the current folder path
      // starts with any configured Finance library ("/sites/DMS/Finance" or
      // "/sites/DMS/Corporate Finance"). The folder path also covers sub-folders
      // like "/sites/DMS/Finance/Interdept".

      // 1) Library root folder path from the list context (most reliable).
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      const listCtx: any = this.context.pageContext.list;
      const listRootUrl: string = (
        (listCtx && (listCtx.serverRelativeUrl || (listCtx.rootFolder && listCtx.rootFolder.serverRelativeUrl))) || ""
      );

      // 2) Current folder path (e.g. from the ?id= query param when inside a sub-folder).
      // Passed raw to isFinancePath, which normalizes/decodes defensively.
      const currentFolderUrl = new URLSearchParams(window.location.search).get("id") || "";

      const isFinanceLibrary =
        isFinancePath(listRootUrl) || isFinancePath(currentFolderUrl);

      const selectedRows = this.context.listView.selectedRows ?? [];

      // Detect folders via FSObjType === "1"; fallback: a FileLeafRef without a .pdf extension and no dot.
      const isFolderRow = (row: typeof selectedRows[number]): boolean => {
        const fsObjType = row.getValueByName("FSObjType");
        if (fsObjType !== undefined && fsObjType !== null && `${fsObjType}` !== "") {
          return `${fsObjType}` === "1";
        }
        const leafRef: string = row.getValueByName("FileLeafRef") || "";
        return leafRef.length > 0 && leafRef.indexOf(".") === -1;
      };

      // Detect PDFs via FileLeafRef ending with .pdf.
      const isPdfRow = (row: typeof selectedRows[number]): boolean => {
        const leafRef: string = row.getValueByName("FileLeafRef") || "";
        return leafRef.toLowerCase().endsWith(".pdf");
      };

      const pdfCount = selectedRows.filter(isPdfRow).length;
      const folderRows = selectedRows.filter(isFolderRow);
      const folderCount = folderRows.length;

      // Show only in Finance for (>=2 PDFs) OR (exactly one folder selected).
      // Keep hidden when exactly 1 PDF is selected (COMMAND_1 handles that) and outside Finance.
      compareBatchCommand.visible =
        isFinanceLibrary && (pdfCount >= 2 || (folderCount === 1 && selectedRows.length === 1));

      this.raiseOnChange();

      // COMMAND_CANCEL_BATCH visibility (Finance library only). Reuses the same
      // isFinanceLibrary / selectedRows / isPdfRow detection computed above. Shown
      // only when, in Finance, exactly one PDF is selected AND that PDF's Processing
      // process has a non-empty BatchId. Defaults hidden and never throws when the
      // BatchId column is missing (handled by _getBatchIdForFileRef).
      const compareCancelBatchCommand: Command = this.tryGetCommand("COMMAND_CANCEL_BATCH");
      if (compareCancelBatchCommand) {
        if (isFinanceLibrary && selectedRows.length === 1 && pdfCount === 1) {
          const singleRow = selectedRows[0];
          const singleFileRef: string = singleRow.getValueByName("FileRef") || "";
          this._getBatchIdForFileRef(singleFileRef).then((batchId) => {
            compareCancelBatchCommand.visible = isFinanceLibrary && batchId.length > 0;
            this.raiseOnChange();
          }).catch(() => {
            compareCancelBatchCommand.visible = false;
            this.raiseOnChange();
          });
        } else {
          compareCancelBatchCommand.visible = false;
          this.raiseOnChange();
        }
      }
    }
  }

  /**
   * Marks all Pending approver tasks of a process as Canceled so they no longer
   * appear as work to do. Failures are logged only: the approval form also checks
   * the process status, so approvers stay blocked even if this update fails.
   */
  private async _cancelPendingTasks(sp: SPFI, processId: number): Promise<void> {
    try {
      const tasks = await sp.web.lists.getByTitle(LIST_TASKS).items
        .select("Id", "ProcessID/Id")
        .expand("ProcessID")
        .filter(`ProcessID/Id eq ${processId} and Status eq 'Pending'`)();

      await Promise.all(tasks.map((task: { Id: number }) =>
        sp.web.lists.getByTitle(LIST_TASKS).items.getById(task.Id).update({
          Status: "Canceled",
          Comments: "Canceled by requestor"
        })
      ));
    } catch (e) {
      console.warn(LOG_SOURCE, "Failed to cancel pending tasks", e);
    }
  }

  private async _checkExistingWorkflow(fileRef: string): Promise<boolean> {
    try {
      const sp: SPFI = getSP(this.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);
      const items = await sp.web.lists.getByTitle(LIST_PROCESS).items
        .select("FileRef0", "HashHex", "Status")
        .filter(`FileRef0 eq '${fileRef.replace(/'/g, "''")}' and Status eq 'Processing'`)
        ();
      return items.length > 0;
    } catch (e) {
      console.error("Failed to check existing workflow", e);
      return false;
    }
  }

  /**
   * Returns the BatchId of the Processing "Approvals Process" item for the given
   * file, or '' when none is found. Tolerant of a missing BatchId column: any
   * error resolves to '' so the command simply stays hidden.
   */
  private async _getBatchIdForFileRef(fileRef: string): Promise<string> {
    try {
      const sp: SPFI = getSP(this.context, `${TENANT_DOMAIN}/${SITES_ESIGN}`);
      const items = await sp.web.lists.getByTitle(LIST_PROCESS).items
        .select("BatchId", "Status")
        .filter(`FileRef0 eq '${fileRef.replace(/'/g, "''")}' and Status eq 'Processing'`)
        ();
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      const first = items[0] as any;
      return first && first.BatchId ? first.BatchId : "";
    } catch (e) {
      console.warn(LOG_SOURCE, "Failed to read BatchId for file", fileRef, e);
      return "";
    }
  }
}
