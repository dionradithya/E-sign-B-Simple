// Approver remark printed in the approval-box Remarks section on approval (see PdfUtils.writeRemark).
import { SPFI } from "@pnp/sp";
import type { PDFDocument } from "pdf-lib";
import { IRemarksArea, IRemarksState } from "../../../common/models/IEsignState";
import { EsignDataService } from "../../../common/services";
import { PdfUtils } from "../../../common/utils";

/** Shown under the Remarks field when the remarks state cannot be read; nothing is written then. */
export const REMARKS_UNAVAILABLE_MESSAGE = "Remarks could not be saved for this request. Clear the Remarks field to approve without them, or contact the administrator.";

export interface IRemarkWriter {
    /** Passed to PdfUtils.burnAnnotations: writes the remark into the same PDF save */
    beforeSave: (pdfDoc: PDFDocument) => Promise<void>;
    /** Remarks state after the write; undefined until beforeSave has run */
    nextState: () => IRemarksState | undefined;
}

export interface IRemarkInput {
    processId: number;
    area: IRemarksArea;
    label: string;
    name: string;
    text: string;
    processTitle: string;
}

/** dd/mm/yy */
function formatRemarkDate(date: Date): string {
    const pad = (n: number): string => (n < 10 ? `0${n}` : String(n));
    return `${pad(date.getDate())}/${pad(date.getMonth() + 1)}/${String(date.getFullYear()).slice(-2)}`;
}

/**
 * Reads where the next remark goes (RemarksData) and returns the writer for the approval save.
 * Throws when RemarksData cannot be read, so no remark is printed without its position being tracked.
 */
export async function prepareRemarkWriter(sp: SPFI, input: IRemarkInput): Promise<IRemarkWriter> {
    const state = await EsignDataService.getRemarksState(sp, input.processId);
    let next: IRemarksState | undefined;
    return {
        beforeSave: async (pdfDoc: PDFDocument): Promise<void> => {
            next = await PdfUtils.writeRemark(pdfDoc, input.area, state, {
                label: input.label,
                name: input.name,
                date: formatRemarkDate(new Date()),
                text: input.text
            }, input.processTitle);
        },
        nextState: () => next
    };
}

/** Saves the remarks state after the approval; a failure is only logged (the remark is already in the PDF). */
export async function saveRemarkState(sp: SPFI, processId: number, writer: IRemarkWriter | undefined): Promise<void> {
    const next = writer ? writer.nextState() : undefined;
    if (!next) return;
    try {
        await EsignDataService.saveRemarksState(sp, processId, next);
    } catch (err) {
        console.warn("Failed to update RemarksData in Process List", err);
    }
}
