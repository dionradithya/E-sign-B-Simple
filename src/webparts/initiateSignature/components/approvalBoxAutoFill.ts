import { IApprovalMapItem } from '../../../common/services/ApprovalService';
import { IGridBox } from '../../../common/models/IEsignState';
import { computeGridBoxLayout } from '../../../common/utils/GridBoxLayout';
import type { ISignaturePlaceholder } from './PdfViewer';

/**
 * A position/size rectangle in page-percent (0-100), the same unit used by grid boxes and
 * signature placeholders.
 */
export interface IRect {
    x: number;
    y: number;
    width: number;
    height: number;
}

/**
 * The two placeholder anchors for one grid-box cell: the LEFT "initial" rect and the CENTER/RIGHT
 * "signature" rect, both in page-percent.
 */
export interface ICellPlaceholderRects {
    initialRect: IRect;
    signatureRect: IRect;
}

/**
 * Pure row match for an Approval Map role code.
 * - 0 rows match -> undefined (the slot is skipped; not an error, e.g. the optional GH initial).
 * - >1 rows match -> console.warn naming the role and return the first match.
 * - exactly 1 -> that row.
 * Does no I/O and takes no SPFI/context, so it is unit-testable with a stubbed array.
 */
export const resolveRoleRow = (role: string, approvalMap: IApprovalMapItem[]): IApprovalMapItem | undefined => {
    const rows = approvalMap.filter(m => m.Role === role);
    if (rows.length === 0) return undefined;
    if (rows.length > 1) {
        console.warn(`Approval Map has multiple rows for role "${role}"; using the first.`);
    }
    return rows[0];
};

/**
 * Pure coordinate math: given a grid box and a cell index, returns the LEFT (initial) and
 * CENTER (signature) placeholder rects in page-percent. Reuses computeGridBoxLayout so the cell
 * geometry stays the single source of truth shared with the on-screen preview and the PDF output.
 *
 * Layout per cell body (the rectangle below the cell's header band, inside the cell's column):
 * - SIGNATURE: a large rect CENTERED horizontally in the cell and vertically between the header
 *   band and the footer label, sized to stay clear of both.
 * - INITIAL: a medium rect in the LOWER part of the cell body, pinned LEFT (its left edge a small
 *   padding in from the cell's left inner edge, its bottom a small padding above the cell bottom).
 * The two sit on a diagonal and MAY overlap; each is clamped only to the cell body bounds, never to
 * avoid the other.
 */
export const computeCellPlaceholderRects = (box: IGridBox, cellIndex: number): ICellPlaceholderRects => {
    // Pass the box's percent width/height so every returned value is already page-percent.
    const layout = computeGridBoxLayout(box.width, box.height, box.rows, box.cols, !!box.remarks);
    const colW = layout.colW;

    const ri = Math.floor(cellIndex / box.cols);
    const c = cellIndex % box.cols;
    const row = layout.rows[ri];

    const cellBodyLeft = box.x + colW * c;
    const cellBodyRight = cellBodyLeft + colW;
    const cellBodyTop = box.y + row.top + row.headerH;
    const cellBodyHeight = row.bottom - (row.top + row.headerH);
    const cellBodyBottom = cellBodyTop + cellBodyHeight;

    const padX = colW * 0.04;
    const padY = cellBodyHeight * 0.05;

    // SIGNATURE: centered in the cell, between the header band and the footer label (e.g. "Treasury",
    // drawn at r.bottom - headerH * 0.35). Its size is capped by the free space above the footer so it
    // never covers the label or leaves the cell.
    const footerTop = cellBodyBottom - row.headerH * 1.15;
    const sigW = Math.min(colW * 0.72, colW - 2 * padX);
    const sigH = Math.max(0, Math.min(cellBodyHeight * 0.68, footerTop - cellBodyTop - 2 * padY));
    const sigX = cellBodyLeft + (cellBodyRight - cellBodyLeft - sigW) / 2;
    const sigY = cellBodyTop + (footerTop - cellBodyTop - sigH) / 2;

    // INITIAL: bottom-aligned, pinned left. Left edge sits padX in from the cell's left inner
    // edge; bottom sits padY above the cell bottom. Clamped to stay within the cell body. No
    // dependency on the signature rect or the footer label, so overlap with them is allowed.
    const initW = colW * 0.45;
    const initH = cellBodyHeight * 0.52;
    const initX = cellBodyLeft + padX;
    const initY = Math.min(cellBodyBottom - padY - initH, cellBodyBottom - initH);

    return {
        initialRect: { x: initX, y: initY, width: initW, height: initH },
        signatureRect: { x: sigX, y: sigY, width: sigW, height: sigH }
    };
};

/** Smallest allowed anchored size, in page-percent, on either axis. */
const MIN_ANCHOR_PCT = 0.1;

/**
 * A placeholder is anchored iff all three anchor fields are present and valid. Shared by BOTH the
 * lock logic (PdfViewer) and the track logic (recompute) so lock and track can never disagree.
 */
export const isAnchoredPlaceholder = (p: ISignaturePlaceholder): boolean =>
    !!p.gridBoxId &&
    p.cellIndex !== undefined &&
    (p.anchorSlot === 'initial' || p.anchorSlot === 'signature');

/**
 * Re-derive x/y/width/height for every placeholder anchored to `box` from the box geometry,
 * using computeCellPlaceholderRects so creation, move and resize all share the same cell math.
 * Placeholders not anchored to this box are returned unchanged (reference-equal). Anchor fields,
 * id, page, approverId and checklist flags are preserved.
 *
 * An anchored placeholder whose stamped cellIndex no longer fits the box's current rows*cols
 * (e.g. a 2x2 box edited down to 1x1) is FROZEN at its last coords rather than recomputed, so
 * computeCellPlaceholderRects is never called with an out-of-range cell. This is defense in depth:
 * the Rows/Cols sidebar inputs are also disabled for boxes with anchored placeholders, so in
 * normal use cellIndex always fits.
 */
export const recomputeAnchoredPlaceholders = (
    box: IGridBox,
    placeholders: ISignaturePlaceholder[]
): ISignaturePlaceholder[] =>
    placeholders.map(p => {
        if (!isAnchoredPlaceholder(p) || p.gridBoxId !== box.id) return p;
        if ((p.cellIndex as number) >= box.rows * box.cols) return p; // frozen: out-of-range cell
        const rects = computeCellPlaceholderRects(box, p.cellIndex as number);
        const r = p.anchorSlot === 'initial' ? rects.initialRect : rects.signatureRect;
        return {
            ...p,
            x: r.x,
            y: r.y,
            width: Math.max(MIN_ANCHOR_PCT, r.width),
            height: Math.max(MIN_ANCHOR_PCT, r.height)
        };
    });
