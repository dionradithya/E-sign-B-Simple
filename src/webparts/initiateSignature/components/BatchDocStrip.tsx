import * as React from 'react';
import { formatBatchHeader } from '../../../common/utils/BatchTabUtils';

/** Requestor-side status of a batch document. */
export type BatchDocStatus = 'To do' | 'Ready' | 'Error';

export interface IBatchDocTab {
    key: string;
    fileName: string;
    status: BatchDocStatus;
    /** Shown as the tooltip (e.g. why the document has an error) */
    note?: string;
}

export interface IBatchDocStripProps {
    docs: IBatchDocTab[];
    activeIndex: number;
    onSelect: (index: number) => void;
    /** Takes a document out of the batch (asks first); no × is shown when undefined or only one document is left */
    onRemove?: (index: number) => void;
    /** True while the batch is being sent */
    disabled?: boolean;
}

/** Height of one row of buttons (31px button + 6px gap); the grid shows at most MAX_ROWS rows, then scrolls. */
const ROW_HEIGHT = 37;
const MAX_ROWS = 3;

const gridStyle: React.CSSProperties = {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fill, minmax(170px, 1fr))',
    gap: 6,
    maxHeight: ROW_HEIGHT * MAX_ROWS,
    overflowY: 'auto',
    paddingRight: 2
};

const buttonStyle: React.CSSProperties = {
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap',
    textAlign: 'left'
};

/** Bootstrap look per status, as before: active blue, ready green, error red outline, otherwise grey outline. */
const buttonClass = (status: BatchDocStatus, isActive: boolean): string =>
    `btn btn-sm ${isActive ? 'btn-primary' : status === 'Error' ? 'btn-outline-danger' : status === 'Ready' ? 'btn-success' : 'btn-outline-secondary'}`;

/** × in the right end of a document button; the button keeps room for it (paddingRight). */
const removeStyle: React.CSSProperties = {
    position: 'absolute',
    top: '50%',
    right: 4,
    transform: 'translateY(-50%)',
    width: 22,
    height: 22,
    padding: 0,
    lineHeight: '20px',
    fontSize: 14,
    border: 'none',
    borderRadius: '50%',
    background: 'transparent',
    color: 'inherit',
    opacity: 0.75,
    cursor: 'pointer'
};

/** Document buttons of the batch request page, laid out in an even grid that wraps (no carousel). */
export const BatchDocStrip: React.FC<IBatchDocStripProps> = ({ docs, activeIndex, onSelect, onRemove, disabled }) => {
    const canRemove = !!onRemove && docs.length > 1;
    const gridRef = React.useRef<HTMLDivElement>(null);
    const ready = docs.filter(d => d.status === 'Ready').length;

    // Keep the active document visible when the list scrolls (e.g. a notice opened document 25)
    React.useEffect(() => {
        const grid = gridRef.current;
        const active = grid ? grid.querySelector<HTMLElement>('[aria-pressed="true"]') : null;
        if (!grid || !active) return;
        const top = active.offsetTop; // relative to the grid (position: relative)
        if (top < grid.scrollTop) grid.scrollTop = top;
        else if (top + active.offsetHeight > grid.scrollTop + grid.clientHeight) grid.scrollTop = top + active.offsetHeight - grid.clientHeight;
    }, [activeIndex, docs.length]);

    return (
        <div className="p-2 border-bottom bg-white shadow-sm" role="group" aria-label="Batch documents">
            <div className="text-muted mb-2" style={{ fontSize: 12 }}>
                {formatBatchHeader(docs.length)} — configuring {activeIndex + 1} · {ready} of {docs.length} ready
            </div>
            <div ref={gridRef} style={{ ...gridStyle, position: 'relative' }}>
                {docs.map((d, i) => {
                    const isActive = i === activeIndex;
                    return (
                        <div key={d.key} style={{ position: 'relative', minWidth: 0 }}>
                            <button
                                type="button"
                                onClick={() => onSelect(i)}
                                title={d.note ? `${d.fileName}: ${d.note}` : d.fileName}
                                aria-pressed={isActive}
                                className={buttonClass(d.status, isActive)}
                                style={{ ...buttonStyle, width: '100%', paddingRight: canRemove ? 26 : undefined }}
                            >
                                {d.status === 'Error' ? '⚠ ' : d.status === 'Ready' ? '✓ ' : ''}{i + 1}. {d.fileName}
                            </button>
                            {canRemove && (
                                <button
                                    type="button"
                                    onClick={() => onRemove && onRemove(i)}
                                    disabled={disabled}
                                    title={`Remove ${d.fileName} from this batch`}
                                    aria-label={`Remove ${d.fileName} from this batch`}
                                    className={isActive || d.status === 'Ready' ? 'text-white' : undefined}
                                    style={removeStyle}
                                >
                                    ×
                                </button>
                            )}
                        </div>
                    );
                })}
            </div>
        </div>
    );
};
