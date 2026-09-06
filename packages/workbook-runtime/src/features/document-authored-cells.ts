import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { decodeDocumentCellFormat } from "../model/authored-cell-format";
import { decodeDocumentHyperlink, decodeDocumentNote } from "../model/document-annotations";
import { decodeDocumentCommentThread } from "../model/document-comments";
import { decodeDocumentContent } from "../model/document-content";
import { readDocumentRecord } from "../model/document-record";
import type { AuthoredCell } from "../model/workbook";
import { prepareDocumentCellRecords } from "./document-cell-records";

/** One complete authored-cell store, prepared privately. Cross-sheet links and
 * formula/result ownership remain the responsibility of document assembly. */
export function prepareDocumentAuthoredCells(input: unknown, grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  return prepareDocumentCellRecords<AuthoredCell>(input, grid, input => {
    const record = readDocumentRecord(input, ["content", "format", "hyperlink", "note", "commentThread"]);
    const content = decodeDocumentContent(record.content);
    const format = record.format === undefined ? undefined : decodeDocumentCellFormat(record.format);
    return ownData({content, ...(format === undefined ? {} : {format}),
      ...(record.hyperlink === undefined ? {} : {hyperlink: decodeDocumentHyperlink(record.hyperlink, budget)}),
      ...(record.note === undefined ? {} : {note: decodeDocumentNote(record.note)}),
      ...(record.commentThread === undefined ? {} : {commentThread: decodeDocumentCommentThread(record.commentThread, budget)}),
    });
  }, budget);
}
