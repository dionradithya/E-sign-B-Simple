import * as React from 'react';
import { IconButton, IButtonStyles } from '@fluentui/react';

/** Header, carousel, and trailing content; wraps only on narrow screens (the header then sits above the carousel). */
const barStyle: React.CSSProperties = {
    display: 'flex',
    flexWrap: 'wrap',
    alignItems: 'center',
    gap: 6,
    padding: 8,
    backgroundColor: '#ffffff',
    borderBottom: '1px solid #edebe9',
    boxShadow: '0 1px 2px rgba(0,0,0,0.08)'
};

const headerStyle: React.CSSProperties = {
    fontSize: 12,
    color: '#605e5c',
    marginRight: 8,
    whiteSpace: 'nowrap'
};

/** Arrow buttons plus the scroll area; takes the remaining width of the bar. */
const carouselStyle: React.CSSProperties = {
    display: 'flex',
    alignItems: 'center',
    gap: 2,
    flex: '1 1 240px',
    minWidth: 0
};

/** Tabs stay on one row and scroll sideways; position: relative makes tab offsetLeft relative to it. */
const scrollerStyle: React.CSSProperties = {
    position: 'relative',
    display: 'flex',
    alignItems: 'center',
    gap: 6,
    flex: 1,
    minWidth: 0,
    overflowX: 'auto',
    overflowY: 'hidden',
    scrollBehavior: 'smooth',
    scrollbarWidth: 'none',
    padding: '2px 0'
};

const SCROLLER_CLASS = 'esign-batch-tab-scroller';
/** Hides the WebKit scrollbar of the scroll area (scrollbarWidth covers Firefox). */
const SCROLLER_CSS = `.${SCROLLER_CLASS}::-webkit-scrollbar { display: none; }`;

const arrowStyles: IButtonStyles = {
    root: { width: 28, height: 28, flexShrink: 0 },
    rootDisabled: { backgroundColor: 'transparent' }
};

/** Extra space kept beside a tab scrolled into view, so the neighbouring tab edge stays visible. */
const SCROLL_MARGIN = 24;

/** Tab button look shared by the batch strips (one row, no shrinking). */
export const tabButtonStyles: IButtonStyles = {
    root: { height: 28, minWidth: 0, padding: '0 8px', borderRadius: 2, flexShrink: 0 },
    flexContainer: { alignItems: 'center', flexWrap: 'nowrap' },
    label: { margin: 0 }
};

/** Truncated tab label; the full name goes in the button title. */
export const tabLabelStyle: React.CSSProperties = {
    maxWidth: 160,
    overflow: 'hidden',
    textOverflow: 'ellipsis',
    whiteSpace: 'nowrap'
};

/** Status pill shown after a tab label. */
export function tabPillStyle(color: string): React.CSSProperties {
    return {
        marginLeft: 6,
        padding: '1px 6px',
        borderRadius: 8,
        fontSize: 10,
        fontWeight: 600,
        lineHeight: '14px',
        color: '#ffffff',
        backgroundColor: color,
        border: '1px solid #ffffff',
        whiteSpace: 'nowrap'
    };
}

export interface ITabCarouselProps {
    /** Text before the tabs, e.g. "Batch (3 documents) — 1 of 3 completed" */
    header: React.ReactNode;
    ariaLabel: string;
    /** Changes when the active tab changes, so it is scrolled into view */
    activeKey: string | number | undefined;
    tabCount: number;
    /** The tab buttons; the active one carries aria-pressed="true" */
    children: React.ReactNode;
    /** Content at the right end of the bar (e.g. a Close button) */
    trailing?: React.ReactNode;
}

/**
 * One-row tab bar used for batch documents (approver and requestor side). The arrows, shown only
 * when the tabs overflow, scroll by most of the visible width, and the active tab is scrolled into
 * view. Only scroll position is kept as local state.
 */
export const TabCarousel: React.FC<ITabCarouselProps> = ({ header, ariaLabel, activeKey, tabCount, children, trailing }) => {
    const scrollerRef = React.useRef<HTMLDivElement>(null);
    const [canScrollLeft, setCanScrollLeft] = React.useState(false);
    const [canScrollRight, setCanScrollRight] = React.useState(false);

    const updateArrows = React.useCallback((): void => {
        const el = scrollerRef.current;
        if (!el) return;
        setCanScrollLeft(el.scrollLeft > 1);
        setCanScrollRight(el.scrollLeft + el.clientWidth < el.scrollWidth - 1);
    }, []);

    // Re-check on resize of the scroll area (or the window, where ResizeObserver is missing)
    React.useEffect(() => {
        const el = scrollerRef.current;
        if (!el) return undefined;
        updateArrows();
        if (typeof ResizeObserver !== 'undefined') {
            const observer = new ResizeObserver(() => updateArrows());
            observer.observe(el);
            return () => observer.disconnect();
        }
        window.addEventListener('resize', updateArrows);
        return () => window.removeEventListener('resize', updateArrows);
    }, [updateArrows]);

    // Keep the active tab visible when it changes; scrolls only the strip, never the page.
    React.useEffect(() => {
        const el = scrollerRef.current;
        const active = el ? el.querySelector<HTMLElement>('[aria-pressed="true"]') : null;
        if (el && active) {
            const left = active.offsetLeft;
            const right = left + active.offsetWidth;
            if (left < el.scrollLeft) el.scrollLeft = Math.max(0, left - SCROLL_MARGIN);
            else if (right > el.scrollLeft + el.clientWidth) el.scrollLeft = right - el.clientWidth + SCROLL_MARGIN;
        }
        updateArrows();
    }, [activeKey, tabCount, updateArrows]);

    const scrollByPage = (direction: -1 | 1): void => {
        const el = scrollerRef.current;
        if (el) el.scrollLeft += direction * Math.max(120, el.clientWidth * 0.8);
    };

    const hasOverflow = canScrollLeft || canScrollRight;

    return (
        <div style={barStyle} role="toolbar" aria-label={ariaLabel}>
            <style>{SCROLLER_CSS}</style>
            <span style={headerStyle}>{header}</span>
            <div style={carouselStyle}>
                {hasOverflow && (
                    <IconButton
                        styles={arrowStyles}
                        iconProps={{ iconName: 'ChevronLeft' }}
                        title="Previous documents"
                        ariaLabel="Scroll to previous documents"
                        disabled={!canScrollLeft}
                        onClick={() => scrollByPage(-1)}
                    />
                )}
                <div ref={scrollerRef} className={SCROLLER_CLASS} style={scrollerStyle} onScroll={updateArrows}>
                    {children}
                </div>
                {hasOverflow && (
                    <IconButton
                        styles={arrowStyles}
                        iconProps={{ iconName: 'ChevronRight' }}
                        title="Next documents"
                        ariaLabel="Scroll to next documents"
                        disabled={!canScrollRight}
                        onClick={() => scrollByPage(1)}
                    />
                )}
            </div>
            {trailing}
        </div>
    );
};
