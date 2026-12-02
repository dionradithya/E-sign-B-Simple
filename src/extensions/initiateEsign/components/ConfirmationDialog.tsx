import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { BaseDialog, IDialogConfiguration } from '@microsoft/sp-dialog';
import { DialogFooter, PrimaryButton, DefaultButton, DialogContent } from '@fluentui/react';
import { ConfirmContent, dangerButtonStyles } from '../../../common/components/ConfirmDialog';

export interface IConfirmationOptions {
  /** What happens after confirming, one point per line */
  consequences?: string[];
  confirmText?: string;
  cancelText?: string;
  /** Red confirm button for actions that cannot be undone (default true); false for safe actions like Restore or Resync */
  danger?: boolean;
}

/** "Are you sure?" dialog for list commands; read `isConfirmed` after `show()` resolves. */
export default class ConfirmationDialog extends BaseDialog {
  public message: string;
  public title: string;
  public isConfirmed: boolean = false;
  private readonly _options: IConfirmationOptions;

  constructor(message: string, title: string = "Confirm Action", options: IConfirmationOptions = {}) {
    super();
    this.message = message;
    this.title = title;
    this._options = options;
  }

  public render(): void {
    ReactDOM.render(
      <DialogContent title={this.title} onDismiss={this._close} showCloseButton={true}>
        <ConfirmContent message={this.message} consequences={this._options.consequences} />
        <DialogFooter>
          <PrimaryButton text={this._options.confirmText || "Yes, Cancel Request"} onClick={this._submit} styles={this._options.danger === false ? undefined : dangerButtonStyles} />
          <DefaultButton text={this._options.cancelText || "No, Keep It"} onClick={this._close} />
        </DialogFooter>
      </DialogContent>,
      this.domElement
    );
  }

  public getConfig(): IDialogConfiguration {
    return { isBlocking: false };
  }

  private _close = (): void => {
    this.isConfirmed = false;
    this.close().catch(console.error);
  }

  private _submit = (): void => {
    this.isConfirmed = true;
    this.close().catch(console.error);
  }

  protected onAfterClose(): void {
    super.onAfterClose();
    // Clean up
    ReactDOM.unmountComponentAtNode(this.domElement);
  }
}
