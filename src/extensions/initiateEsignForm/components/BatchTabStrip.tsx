import * as React from 'react';
import { DefaultButton, PrimaryButton, IButtonStyles, Spinner, SpinnerSize, ISpinnerStyles, Dialog, DialogType, DialogFooter } from '@fluentui/react';
import { IBatchTabView, TabStatus } from '../../../common/models/IBatchTabs';
import { formatBatchHeader, formatBatchProgress } from '../../../common/utils/BatchTabUtils';
import { TabCarousel, tabButtonStyles, tabLabelStyle, tabPillStyle } from '../../../common/components/TabCarousel';

export interface IBatchTabStripProps {
    /** Views from buildTabViews: label = formatTabLabel (truncated), title = full file name. */
    tabs: IBatchTabView[];
    disabled: boolean;
    onSelect: (taskId: number) => void;
    /** True while a save is running (D12). */
    closeDisabled: boolean;
    /** Leaves the batch for the Redirect_Page (D12). */
    onClose: () => void;
}

/** Status colors: each status is shown as text plus color (Requirement 4.8). */
export const TAB_STATUS_COLORS: Record<TabStatus, string> = {
    Pending: '#605e5c',
    Signed: '#0078d4',
    Approved: '#107c10',
    Rejected: '#a4262c',
    Canceled: '#8a8886',
    Error: '#d83b01'
};

const dirtyStyle: React.CSSProperties = {
    marginLeft: 4,
    fontSize: 10,
    lineHeight: '10px'
};

/** marginLeft: auto pushes the Close button to the right end of the bar. */
const closeButtonStyles: IButtonStyles = {
    root: { height: 28, minWidth: 0, padding: '0 12px', borderRadius: 2, marginLeft: 'auto' }
};

/** Spinner shown in place of the status pill while the tab document loads (Requirement 10.10). */
const spinnerStyles: ISpinnerStyles = { root: { marginLeft: 6 } };

function pillStyle(status: TabStatus): React.CSSProperties {
    return tabPillStyle(TAB_STATUS_COLORS[status]);
}

/** "{label}, {status}{, loading}{, unsaved changes}" */
export function formatTabAriaLabel(tab: IBatchTabView): string {
    return `${tab.label}, ${tab.status}${tab.isLoading ? ', loading' : ''}${tab.isDirty ? ', unsaved changes' : ''}`;
}

/**
 * Presentational tab strip for the approver batch form, on the shared one-row TabCarousel
 * (arrows when the tabs overflow, active tab kept in view).
 */
export const BatchTabStrip: React.FC<IBatchTabStripProps> = (props: IBatchTabStripProps) => {
    const { tabs, disabled, onSelect, closeDisabled, onClose } = props;
    // Keep the active tab visible when it changes (also after "next tab" from the step dialog)
    const activeTaskId = (tabs.find(t => t.isActive) || { taskId: undefined }).taskId;

    return (
        <TabCarousel
            header={<>{formatBatchHeader(tabs.length)} — {formatBatchProgress(tabs)}</>}
            ariaLabel="Batch documents"
            activeKey={activeTaskId}
            tabCount={tabs.length}
            trailing={
                <DefaultButton
                    styles={closeButtonStyles}
                    text="Close"
                    title="Close the batch and return to the approval list"
                    disabled={closeDisabled}
                    onClick={onClose}
                />
            }
        >
            {tabs.map(tab => {
                const Button = tab.isActive ? PrimaryButton : DefaultButton;
                return (
                    <Button
                        key={tab.taskId}
                        styles={tabButtonStyles}
                        title={tab.title}
                        disabled={disabled}
                        aria-pressed={tab.isActive}
                        ariaLabel={formatTabAriaLabel(tab)}
                        onClick={() => onSelect(tab.taskId)}
                    >
                        <span style={tabLabelStyle}>{tab.label}</span>
                        {tab.isLoading
                            ? <Spinner size={SpinnerSize.xSmall} styles={spinnerStyles} aria-hidden="true" />
                            : <span style={pillStyle(tab.status)} aria-hidden="true">{tab.status}</span>}
                        {tab.isDirty && <span style={dirtyStyle} aria-hidden="true">●</span>}
                    </Button>
                );
            })}
        </TabCarousel>
    );
};

const overlayStyle: React.CSSProperties = {
    position: 'absolute',
    top: 0,
    left: 0,
    right: 0,
    bottom: 0,
    zIndex: 100,
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    backgroundColor: 'rgba(255,255,255,0.6)'
};

/** Progress overlay shown over the form while an approve or reject sequence runs in batch mode (Requirement 5.6). */
export const BatchSavingOverlay: React.FC = () => (
    <div style={overlayStyle} aria-busy="true">
        <Spinner size={SpinnerSize.large} label="Saving..." />
    </div>
);

export interface IBatchStepDialogProps {
    hidden: boolean;
    message: string | undefined;
    onOk: () => void;
}

/** Step confirmation after a batch decision while other tabs remain (Requirement 5.1): one OK button, no timer. */
export const BatchStepDialog: React.FC<IBatchStepDialogProps> = ({ hidden, message, onOk }) => (
    <Dialog
        hidden={hidden}
        onDismiss={() => { /* OK only */ }}
        dialogContentProps={{ type: DialogType.normal, title: 'Decision Saved', subText: message }}
        modalProps={{ isBlocking: true, styles: { main: { maxWidth: 450 } } }}
    >
        <DialogFooter>
            <PrimaryButton onClick={onOk} text="OK" />
        </DialogFooter>
    </Dialog>
);
