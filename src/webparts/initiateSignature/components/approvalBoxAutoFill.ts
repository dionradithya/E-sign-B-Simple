import { IApprovalMapItem } from '../../../common/services/ApprovalService';
import { IGridBox } from '../../../common/models/IEsignState';
import { computeGridBoxLayout } from '../../../common/utils/GridBoxLayout';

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
 * RIGHT (signature) placeholder rects in page-percent. Reuses computeGridBoxLayout so the cell
 * geometry stays the single source of truth shared with the on-screen preview and the PDF output.
 *
 * The initial is centred in the left half of the cell body and the signature in the right half,
 * so the two rects are always disjoint and sit below the cell's header band.
 */
export const computeCellPlaceholderRects = (box: IGridBox, cellIndex: number): ICellPlaceholderRects => {
    // Pass the box's percent width/height so every returned value is already page-percent.
    const layout = computeGridBoxLayout(box.width, box.height, box.rows, box.cols);
    const colW = layout.colW;

    const ri = Math.floor(cellIndex / box.cols);
    const c = cellIndex % box.cols;
    const row = layout.rows[ri];

    const cellBodyLeft = box.x + colW * c;
    const cellBodyTop = box.y + row.top + row.headerH;
    const cellBodyHeight = row.bottom - (row.top + row.headerH);

    const phW = colW * 0.40;
    const phH = cellBodyHeight * 0.55;
    const phTop = cellBodyTop + (cellBodyHeight - phH) / 2;

    // Initial centred in the left half; signature centred in the right half.
    const initX = cellBodyLeft + (colW / 2 - phW) / 2;
    const sigX = cellBodyLeft + colW / 2 + (colW / 2 - phW) / 2;

    return {
        initialRect: { x: initX, y: phTop, width: phW, height: phH },
        signatureRect: { x: sigX, y: phTop, width: phW, height: phH }
    };
};
