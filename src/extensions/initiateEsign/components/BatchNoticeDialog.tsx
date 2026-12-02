import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { BaseDialog, IDialogConfiguration } from '@microsoft/sp-dialog';
import { DialogFooter, PrimaryButton, DialogContent } from '@fluentui/react';
import { IBatchNotice } from '../../../common/utils/BatchErrors';
import { BatchNoticeBody } from '../../../common/components/BatchNotice';

/** Informative batch notice in the document library: what failed, why, and how to fix it. */
export default class BatchNoticeDialog extends BaseDialog {
    constructor(private readonly _notice: IBatchNotice) {
        super();
    }

    public render(): void {
        ReactDOM.render(
            <DialogContent title={this._notice.title} onDismiss={this._close} showCloseButton={true}>
                <BatchNoticeBody notice={this._notice} />
                <DialogFooter>
                    <PrimaryButton text="OK" onClick={this._close} />
                </DialogFooter>
            </DialogContent>,
            this.domElement
        );
    }

    public getConfig(): IDialogConfiguration {
        return { isBlocking: false };
    }

    private _close = (): void => {
        this.close().catch(console.error);
    }

    protected onAfterClose(): void {
        super.onAfterClose();
        ReactDOM.unmountComponentAtNode(this.domElement);
    }
}
