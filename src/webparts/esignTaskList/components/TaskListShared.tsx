// Table helpers shared by the Pending Tasks sections (requests, tasks, Finance batches, approval history).
import * as React from 'react';
import { Stack, Text, PrimaryButton, DefaultButton } from '@fluentui/react';
import styles from './EsignTaskList.module.scss';
import { TENANT_DOMAIN, SITES_ESIGN, LIST_TASKS } from '../../../common/constants';

/** Rows per page in My Active Requests and My Pending Tasks; batches per page in Finance Batches (CC). */
export const PAGE_SIZE = 10;

/**
 * Page numbers to show in the pager. Collapses long ranges with ellipses,
 * e.g. [1, '...', 4, 5, 6, '...', 10]
 */
export const getPageNumbers = (currentPage: number, totalPages: number): (number | '...')[] => {
    if (totalPages <= 7) {
        return Array.from({ length: totalPages }, (_, i) => i + 1);
    }
    const pages: (number | '...')[] = [1];
    const start = Math.max(2, currentPage - 1);
    const end = Math.min(totalPages - 1, currentPage + 1);
    if (start > 2) pages.push('...');
    for (let p = start; p <= end; p++) pages.push(p);
    if (end < totalPages - 1) pages.push('...');
    pages.push(totalPages);
    return pages;
};

export interface IPagerProps {
    page: number;
    totalItems: number;
    itemLabel: string;
    onPageChange: (page: number) => void;
}

/**
 * Pager shown under a table. Renders nothing when everything fits on one page.
 */
export const Pager: React.FC<IPagerProps> = ({ page, totalItems, itemLabel, onPageChange }) => {
    if (totalItems <= PAGE_SIZE) return null;

    const totalPages = Math.ceil(totalItems / PAGE_SIZE);
    const start = (page - 1) * PAGE_SIZE;
    const end = Math.min(start + PAGE_SIZE, totalItems);
    const buttonStyles = { root: { height: 28, minWidth: 32, padding: 0, fontSize: '12px' } };
    const navButtonStyles = { root: { height: 28, minWidth: 0, padding: '0 10px', fontSize: '12px' } };

    return (
        <Stack horizontal horizontalAlign="space-between" verticalAlign="center" wrap tokens={{ childrenGap: 10 }} style={{ marginTop: 12 }}>
            <Text variant="small" style={{ color: '#605e5c' }}>
                Showing {start + 1}–{end} of {totalItems} {itemLabel}
            </Text>
            <Stack horizontal verticalAlign="center" tokens={{ childrenGap: 4 }}>
                <DefaultButton text="Previous" disabled={page === 1} onClick={() => onPageChange(page - 1)} styles={navButtonStyles} />
                {getPageNumbers(page, totalPages).map((p, i) =>
                    p === '...' ? (
                        <span key={`gap-${i}`} style={{ padding: '0 4px', color: '#605e5c' }}>…</span>
                    ) : p === page ? (
                        <PrimaryButton key={p} text={String(p)} aria-current="page" styles={buttonStyles} />
                    ) : (
                        <DefaultButton key={p} text={String(p)} onClick={() => onPageChange(p)} styles={buttonStyles} />
                    )
                )}
                <DefaultButton text="Next" disabled={page === totalPages} onClick={() => onPageChange(page + 1)} styles={navButtonStyles} />
            </Stack>
        </Stack>
    );
};

// ---------------------------------------------------------------------------
// Batch and progress display helpers
// ---------------------------------------------------------------------------

/** Chip colors; a batch always gets the same color, so neighbouring batches are easy to tell apart. */
export const BATCH_COLORS = [
    { bg: '#e8f1fb', fg: '#005a9e' },
    { bg: '#e9f5e9', fg: '#0b6a0b' },
    { bg: '#f4ecfa', fg: '#6b2f9e' },
    { bg: '#fdf1e6', fg: '#8a4300' },
    { bg: '#e6f6f6', fg: '#03676a' },
    { bg: '#fbeaf0', fg: '#9b1d4a' }
];

export const batchColor = (batchId: string): { bg: string; fg: string } => {
    let hash = 0;
    for (let i = 0; i < batchId.length; i++) hash = (hash * 31 + batchId.charCodeAt(i)) | 0;
    return BATCH_COLORS[Math.abs(hash) % BATCH_COLORS.length];
};

/** Short, readable batch code from the BatchId UUID, e.g. "B-3F2A9C". */
export const batchLabel = (batchId: string): string => `B-${batchId.replace(/-/g, '').slice(0, 6).toUpperCase()}`;

export const BatchChip: React.FC<{ batchId?: string; count?: number }> = ({ batchId, count }) => {
    if (!batchId) return <span style={{ color: '#a19f9d' }}>Single</span>;
    const color = batchColor(batchId);
    return (
        <span className={styles.batchChip} style={{ backgroundColor: color.bg, color: color.fg }} title={`Batch ${batchId}`}>
            <span className={styles.batchDot} style={{ backgroundColor: color.fg }} />
            {batchLabel(batchId)}{count && count > 1 ? ` · ${count} docs` : ''}
        </span>
    );
};

/** "Step 2 of 4 · Waiting: Name" on one line; the full text is in the tooltip. */
export const StepCell: React.FC<{ step?: number; total?: number; waitingFor?: string[]; loading?: boolean }> = ({ step, total, waitingFor, loading }) => {
    if (loading) return <span style={{ color: '#a19f9d' }}>…</span>;
    const stepText = step !== undefined ? (total ? `Step ${step} of ${total}` : `Step ${step}`) : '';
    const waitingText = waitingFor && waitingFor.length > 0 ? `Waiting: ${waitingFor.join(', ')}` : '';
    if (!stepText && !waitingText) return <span style={{ color: '#a19f9d' }}>-</span>;
    return (
        <span className={styles.stepCell} title={[stepText, waitingText].filter(Boolean).join(' · ')}>
            {stepText && <strong>{stepText}</strong>}
            {stepText && waitingText && <span className={styles.stepSep}>·</span>}
            {waitingText && <span className={styles.stepWaiting}>{waitingText}</span>}
        </span>
    );
};

export const formatDateTime = (value: string): string => {
    const d = new Date(value);
    return `${d.toLocaleDateString()} ${d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}`;
};

export const fileNameOf = (fileRef?: string): string => (fileRef ? fileRef.split('/').pop() || '-' : '-');

export const taskEditUrl = (taskId: number): string => `${TENANT_DOMAIN}/${SITES_ESIGN}/Lists/${LIST_TASKS}/EditForm.aspx?ID=${taskId}`;

/** Number of rows per BatchId in a list, used for the "· n docs" chip suffix. */
export const countByBatch = (processIds: number[], batchIds: Map<number, string>): Map<string, number> => {
    const counts = new Map<string, number>();
    processIds.forEach(id => {
        const batchId = batchIds.get(id);
        if (batchId) counts.set(batchId, (counts.get(batchId) || 0) + 1);
    });
    return counts;
};

export const secondaryButtonStyles = { root: { height: 26, padding: '0 12px', fontSize: '12px', backgroundColor: '#f3f2f1', color: '#323130', border: '1px solid #8a8886' } };
export const primaryButtonStyles = { root: { height: 26, padding: '0 12px', fontSize: '12px' } };

export const SectionTitle: React.FC<{ title: string; count?: number; subtitle?: string }> = ({ title, count, subtitle }) => (
    <div style={{ marginBottom: 10 }}>
        <Stack horizontal verticalAlign="center" tokens={{ childrenGap: 8 }}>
            <Text variant="large" style={{ fontWeight: 600, color: '#005a9e' }}>{title}</Text>
            {count !== undefined && count > 0 && <span className={styles.countPill}>{count}</span>}
        </Stack>
        {subtitle && <Text block variant="small" style={{ color: '#605e5c', marginTop: 2 }}>{subtitle}</Text>}
    </div>
);

/** Pill style of a request or task status. */
export const getStatusBadgeStyle = (status: string): React.CSSProperties => {
    const badge: React.CSSProperties = {
        backgroundColor: '#f3f2f1',
        color: '#201f1e',
        padding: '2px 8px',
        borderRadius: '12px',
        fontSize: '12px',
        fontWeight: 600,
        display: 'inline-block'
    };

    switch (status) {
        case 'Processing':
            badge.backgroundColor = 'rgba(0, 120, 212, 0.1)'; // Light Blue
            badge.color = '#005a9e';
            break;
        case 'Approved':
            badge.backgroundColor = 'rgba(16, 124, 16, 0.1)'; // Light Green
            badge.color = '#107c10';
            break;
        case 'Rejected':
        case 'Canceled':
            badge.backgroundColor = 'rgba(168, 0, 0, 0.1)'; // Light Red
            badge.color = '#a80000';
            break;
        case 'Expired':
            badge.backgroundColor = 'rgba(255, 170, 0, 0.1)'; // Light Orange
            badge.color = '#da3b01';
            break;
        case 'Pending':
            badge.backgroundColor = 'rgba(0, 120, 212, 0.1)'; // Light Blue
            badge.color = '#106fb8d5';
            break;
    }
    return badge;
};
