import * as React from 'react';
import { MessageBar, MessageBarType, DefaultButton, Stack, Text } from '@fluentui/react';
import { ITabNotice } from '../../../common/models/IBatchTabs';
import { STATUS_UNVERIFIED_TITLE } from './BatchTabController';

export interface IBatchTabNoticeProps {
    notice: ITabNotice;
    padding: number | string;
    /** True while a save, cancel, or status re-read is running. */
    disabled: boolean;
    /** Re-reads the tab status after a "could not be verified" notice (Requirement 7.6). */
    onRetry: () => void;
}

const NOTICE_TYPES: Record<ITabNotice['type'], MessageBarType> = {
    canceled: MessageBarType.warning,
    actioned: MessageBarType.info,
    notFound: MessageBarType.error,
    error: MessageBarType.error
};

/** Inline message of the active batch tab, shown in the document area instead of a redirecting dialog. */
export const BatchTabNotice: React.FC<IBatchTabNoticeProps> = ({ notice, padding, disabled, onRetry }) => {
    return (
        <div style={{ padding }}>
            <MessageBar messageBarType={NOTICE_TYPES[notice.type]} isMultiline={true}>
                <Stack tokens={{ childrenGap: 4 }}>
                    <Text variant="mediumPlus" styles={{ root: { fontWeight: 600 } }}>{notice.title}</Text>
                    <Text>{notice.message}</Text>
                    {notice.details && notice.details.map(d => (
                        <Text key={d.label}><strong>{d.label}:</strong> {d.value}</Text>
                    ))}
                    {notice.title === STATUS_UNVERIFIED_TITLE && (
                        <Stack horizontal>
                            <DefaultButton text="Retry" onClick={() => onRetry()} disabled={disabled} />
                        </Stack>
                    )}
                </Stack>
            </MessageBar>
        </div>
    );
};
