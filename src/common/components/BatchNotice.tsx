import * as React from 'react';
import { Text, Stack } from '@fluentui/react';
import { IBatchNotice } from '../utils/BatchErrors';

/** Issues listed in full; the rest are counted. */
const MAX_LISTED_ISSUES = 10;

const blockStyle: React.CSSProperties = { margin: '4px 0 0', paddingLeft: 20 };
const nameStyle: React.CSSProperties = { fontWeight: 600, wordBreak: 'break-all' };

/** Body of a batch notice: summary, affected documents with cause and fix, next steps, technical details. */
export const BatchNoticeBody: React.FC<{ notice: IBatchNotice }> = ({ notice }) => {
    const issues = notice.issues || [];
    const shown = issues.slice(0, MAX_LISTED_ISSUES);
    const rest = issues.length - shown.length;
    return (
        <Stack tokens={{ childrenGap: 12 }} style={{ maxWidth: 560 }}>
            <Text block>{notice.summary}</Text>

            {shown.length > 0 && (
                <ul style={blockStyle}>
                    {shown.map((issue, i) => (
                        <li key={`${issue.name}-${i}`} style={{ marginBottom: 8 }}>
                            <Text block style={nameStyle}>{issue.name}</Text>
                            <Text block variant="small"><b>Cause:</b> {issue.cause}</Text>
                            <Text block variant="small"><b>Fix:</b> {issue.solution}</Text>
                        </li>
                    ))}
                    {rest > 0 && <li><Text variant="small">and {rest} more</Text></li>}
                </ul>
            )}

            {notice.steps && notice.steps.length > 0 && (
                <div>
                    <Text block style={{ fontWeight: 600 }}>What to do</Text>
                    <ol style={blockStyle}>
                        {notice.steps.map((step, i) => <li key={i}><Text variant="small">{step}</Text></li>)}
                    </ol>
                </div>
            )}

            {notice.detail && (
                <details>
                    <summary style={{ cursor: 'pointer' }}><Text variant="small">Technical details (for the administrator)</Text></summary>
                    <Text block variant="small" style={{ fontFamily: 'Consolas, monospace', wordBreak: 'break-all', marginTop: 4 }}>{notice.detail}</Text>
                </details>
            )}
        </Stack>
    );
};
