import { IGridBoxCell } from '../models/IEsignState';

/**
 * Shared look of the requestor grid box (approval stamp).
 * Used by both the on-screen preview (PdfViewer) and the PDF output (PdfUtils.drawGridBoxes),
 * so what the requestor sees is what gets burned into the document.
 */
export const GRID_BOX_COLORS = {
    band: '#D6E6F2',       // Light blue header band
    line: '#1F6491',       // Blue lines
    text: '#1F6491',       // Blue labels
    title: '#D4151C'       // Red title
};

export const DEFAULT_GRID_BOX_TITLE = 'Received From PIC';

export const DEFAULT_GRID_BOX_CELLS: IGridBoxCell[] = [
    { header: 'Validation By', footer: 'Treasury' },
    { header: 'Checked By', footer: 'Budget Division' },
    { header: 'Checked By', footer: 'Tax Division' },
    { header: 'Approved By', footer: 'GH Finance' }
];

/**
 * Role codes for a single grid-box cell: one for the LEFT "initial" slot and one for the
 * CENTER "signature" slot. `initialRole` is optional because the GH Finance cell has no initial
 * slot by default (the slot is simply skipped when no Approval Map row carries that code).
 */
export interface IGridBoxCellRoles {
    /** Approval Map Role code for the LEFT initial slot; undefined = cell has no initial slot */
    initialRole?: string;
    /** Approval Map Role code for the CENTER signature slot */
    signatureRole: string;
}

/**
 * Single source of truth mapping each grid-box cell to its two Approval Map role codes.
 * Aligned to DEFAULT_GRID_BOX_CELLS by index convention only (0=Treasury top-left,
 * 1=Budget top-right, 2=Tax bottom-left, 3=GH Finance bottom-right). This is a standalone
 * array that deliberately shares no type with DEFAULT_GRID_BOX_CELLS so the on-screen/PDF cell
 * model stays unchanged and the role mapping can be edited in isolation.
 */
export const GRID_BOX_CELL_ROLES: IGridBoxCellRoles[] = [
    { initialRole: 'FIN_TREASURY_INIT', signatureRole: 'FIN_TREASURY_SIGN' }, // 0 Treasury
    { initialRole: 'FIN_BUDGET_INIT', signatureRole: 'FIN_BUDGET_SIGN' },     // 1 Budget Division
    { initialRole: 'FIN_TAX_INIT', signatureRole: 'FIN_TAX_SIGN' },           // 2 Tax Division
    { initialRole: 'FIN_GH_INIT', signatureRole: 'FIN_GH_SIGN' }              // 3 GH Finance
];

/**
 * Keeps existing cell labels when rows/cols change; new cells start empty.
 */
export const resizeGridBoxCells = (cells: IGridBoxCell[], rows: number, cols: number): IGridBoxCell[] =>
    Array.from({ length: rows * cols }, (_, i) => cells[i] || { header: '', footer: '' });

export interface IGridBoxRowLayout {
    top: number;
    headerH: number;
    bottom: number;
}

/**
 * All values are in the same unit as w/h (px on screen, points in the PDF),
 * measured from the box's top-left corner.
 */
export interface IGridBoxLayout {
    lineWidth: number;
    padX: number;
    titleH: number;
    titleSize: number;
    titleBaseline: number;
    /** Baseline of the typed dots in the title area */
    dotY: number;
    /** Fill-in segments [x1, x2]: left, middle (after the colon) and right (under the title) */
    dotLines: [number, number][];
    colonX: number;
    rows: IGridBoxRowLayout[];
    colW: number;
    textSize: number;
    /** Remarks row under the cells; undefined when the box has none */
    remarks?: IRemarksLayout;
}

/** Remarks row of a grid box, in the same unit as the box layout, measured from the box's top-left corner. */
export interface IRemarksLayout {
    /** Top edge of the row (divider line under the last cell row) */
    top: number;
    labelBaseline: number;
    labelSize: number;
    /** Writing area of the approvers' remarks */
    area: { x: number; y: number; width: number; height: number };
    /** Font size of a remark line */
    fontSize: number;
}

/** Writing lines in the remarks row (more remarks continue on an appended page). */
export const REMARKS_LINES = 3;
/** Remark line height, in multiples of the remark font size. */
export const REMARKS_LINE_HEIGHT = 1.35;
/** Remark font size, in multiples of the cell label size. */
const REMARKS_FONT_RATIO = 0.72;
/** "Remarks:" label baseline below the row top, in multiples of the cell label size. */
const REMARKS_LABEL_BASELINE = 1.25;
/** Gap between the "Remarks:" label baseline and the writing area, in multiples of the cell label size. */
const REMARKS_LABEL_OFFSET = 0.35;
/** Space under the last line, in multiples of the cell label size. */
const REMARKS_BOTTOM_PAD = 0.3;
/** The same gap in multiples of the remark font size (the approval side only knows that size). */
export const REMARKS_LABEL_GAP = REMARKS_LABEL_OFFSET / REMARKS_FONT_RATIO;

/**
 * First name from a display name, for the printed remark prefix:
 * "Dudung A. Dahlan" → "Dudung", "Khairul Anwar (BR)" → "Khairul", "Hermawan, Efano (AI)" → "Efano",
 * "Suryana19637, Nana - IT (KPC)" → "Nana".
 */
export const shortPersonName = (displayName: string): string => {
    const withoutTags = displayName.replace(/\([^)]*\)/g, ' ').trim();
    const comma = withoutTags.indexOf(',');
    const given = (comma !== -1 ? withoutTags.slice(comma + 1) : withoutTags).split(' - ')[0].trim();
    const first = given.split(/\s+/)[0];
    return first || displayName.trim().split(/\s+/)[0] || displayName;
};

/** Printed prefix of a remark: "Treasury (Dudung): ", or "Dudung: " when the approver has no approval-box cell. */
export const formatRemarkPrefix = (label: string, name: string): string => {
    const short = shortPersonName(name);
    return label ? `${label} (${short}): ` : `${short}: `;
};

/** Cell label size per unit of the box height above the remarks row (same formula as computeGridBoxLayout). */
const labelSizePerHeight = (rows: number): number => Math.min(((1 - 0.16) / rows) * 0.15, 0.07) * 0.75;

/**
 * Share of the full box height taken by the remarks row so it holds exactly REMARKS_LINES lines (half a line
 * of slack keeps rounding from adding or dropping one). Every size in the row scales with the height above it,
 * so the share depends only on the number of cell rows.
 */
export const remarksRowRatio = (rows: number): number => {
    const label = labelSizePerHeight(rows);
    const lineH = label * REMARKS_FONT_RATIO * REMARKS_LINE_HEIGHT;
    const k = label * (REMARKS_LABEL_BASELINE + REMARKS_LABEL_OFFSET + REMARKS_BOTTOM_PAD) + (REMARKS_LINES + 0.5) * lineH;
    return k / (1 + k);
};

/**
 * Baselines of the remark lines (relative to the top of the writing area) that fit in `areaHeight`.
 * Shared by the dotted guide lines drawn at initiation and the text burned at approval.
 */
export const remarksLineBaselines = (areaHeight: number, fontSize: number): number[] => {
    const lineH = fontSize * REMARKS_LINE_HEIGHT;
    const count = fontSize > 0 ? Math.floor(areaHeight / lineH) : 0;
    return Array.from({ length: count }, (_, i) => (i + 1) * lineH - fontSize * 0.2);
};

/**
 * Splits `text` into lines no wider than `maxWidth`; the first line may be narrower (`firstWidth`, e.g. after a
 * prefix). Line breaks in the text are kept; a word longer than a line is cut.
 */
export const wrapText = (text: string, firstWidth: number, maxWidth: number, size: number, measure: (text: string, size: number) => number): string[] => {
    const lines: string[] = [];
    const widthFor = (): number => (lines.length === 0 ? firstWidth : maxWidth);
    text.split('\n').forEach(paragraph => {
        let current = '';
        paragraph.split(/\s+/).filter(Boolean).forEach(word => {
            const candidate = current ? `${current} ${word}` : word;
            if (measure(candidate, size) <= widthFor()) { current = candidate; return; }
            if (current) { lines.push(current); current = ''; }
            // Cut a word that is wider than a whole line
            let rest = word;
            while (measure(rest, size) > widthFor() && rest.length > 1) {
                let cut = rest.length - 1;
                while (cut > 1 && measure(rest.slice(0, cut), size) > widthFor()) cut--;
                lines.push(rest.slice(0, cut));
                rest = rest.slice(cut);
            }
            current = rest;
        });
        lines.push(current);
    });
    return lines;
};

export const computeGridBoxLayout = (w: number, fullH: number, rows: number, cols: number, withRemarks: boolean = false): IGridBoxLayout => {
    // With remarks, the title and cells are laid out in the part above the remarks row, exactly as a box of that height
    const remarksH = withRemarks ? fullH * remarksRowRatio(rows) : 0;
    const h = fullH - remarksH;
    const titleH = h * 0.16;
    const rowH = (h - titleH) / rows;
    const headerH = Math.min(rowH * 0.15, h * 0.07);
    const textSize = headerH * 0.75;

    let remarks: IRemarksLayout | undefined;
    if (withRemarks) {
        const padX = w * 0.03;
        const labelBaseline = h + textSize * REMARKS_LABEL_BASELINE;
        const areaTop = labelBaseline + textSize * REMARKS_LABEL_OFFSET;
        remarks = {
            top: h,
            labelBaseline,
            labelSize: textSize,
            area: { x: padX, y: areaTop, width: w - padX * 2, height: Math.max(0, fullH - areaTop - textSize * REMARKS_BOTTOM_PAD) },
            fontSize: textSize * REMARKS_FONT_RATIO
        };
    }

    return {
        lineWidth: Math.max(0.75, h * 0.004),
        padX: w * 0.03,
        titleH,
        titleSize: titleH * 0.32,
        titleBaseline: titleH * 0.36,
        dotY: titleH * 0.86,
        dotLines: [[w * 0.03, w * 0.25], [w * 0.29, w * 0.49], [w * 0.55, w * 0.97]],
        colonX: w * 0.27,
        rows: Array.from({ length: rows }, (_, r) => ({
            top: titleH + rowH * r,
            headerH,
            bottom: titleH + rowH * (r + 1)
        })),
        colW: w / cols,
        textSize,
        remarks
    };
};

/**
 * Shrinks the font size so the text fits in maxWidth.
 * measure(text, size) returns the text width at that size.
 */
export const fitTextSize = (text: string, maxWidth: number, size: number, measure: (text: string, size: number) => number): number => {
    const width = measure(text, size);
    return width > maxWidth && width > 0 ? size * (maxWidth / width) : size;
};

/**
 * Typed dots ("......") that fill the given width, like a printed fill-in line.
 */
export const dotLeader = (width: number, size: number, measure: (text: string, size: number) => number): string => {
    const dotWidth = measure('.', size);
    return dotWidth > 0 ? '.'.repeat(Math.max(0, Math.floor(width / dotWidth))) : '';
};

/**
 * Standard PDF fonts (Helvetica) only support WinAnsi characters; replace anything else so drawing never fails.
 */
export const toWinAnsiText = (text: string): string => text.replace(/[^\n\x20-\x7E\xA0-\xFF]/g, '?');
