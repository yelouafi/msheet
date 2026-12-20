import {captureDocumentFormula} from "../internal/document-cell-captures";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { decodeDocumentCellFormat } from "../model/authored-cell-format";
import { decodeDocumentHyperlink, decodeDocumentNote } from "../model/document-annotations";
import { decodeDocumentCommentThread } from "../model/document-comments";
import { decodeDocumentContentFields } from "../model/document-content";
import { readDocumentRecord } from "../model/document-record";
import type { AuthoredCell } from "../model/workbook";
import { planDocumentCellRecords } from "./document-cell-records";

/** One complete authored-cell store, prepared privately. Cross-sheet links and
 * formula/result ownership remain the responsibility of document assembly. */
export function* planDocumentAuthoredCells(input: unknown, grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  return yield* planDocumentCellRecords<AuthoredCell>(input, grid, {write(input, builder, row, col) {
    const record = readDocumentRecord(input, ["content", "format", "hyperlink", "note", "commentThread"]);
    const fields = decodeDocumentContentFields(record.content, budget);
    if (typeof fields === "string" && record.format === undefined && record.hyperlink === undefined
      && record.note === undefined && record.commentThread === undefined) {
      builder.addCaptured(row, col, captureDocumentFormula(fields));
      return;
    }
    builder.add(row, col, authoredCellFromFields(record, fields, budget));
  }}, budget);
}

export function prepareDocumentAuthoredCells(...args: Parameters<typeof planDocumentAuthoredCells>) {
  const plan = planDocumentAuthoredCells(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}

/** Complete validation shared by logical records and bounded rich pages. */
export function decodeDocumentAuthoredCell(input: unknown, budget: CalculationBudget) {
  const record = readDocumentRecord(input, ["content", "format", "hyperlink", "note", "commentThread"]);
  return authoredCellFromFields(record, decodeDocumentContentFields(record.content, budget), budget);
}
function authoredCellFromFields(record: Readonly<Record<string, unknown>>, fields: ReturnType<typeof decodeDocumentContentFields>, budget: CalculationBudget) {
  const content = typeof fields === "string" ? ownData({kind: "formula" as const, formula: fields}) : fields;
  const format = record.format === undefined ? undefined : decodeDocumentCellFormat(record.format);
  return ownData({content, ...(format === undefined ? {} : {format}),
    ...(record.hyperlink === undefined ? {} : {hyperlink: decodeDocumentHyperlink(record.hyperlink, budget)}),
    ...(record.note === undefined ? {} : {note: decodeDocumentNote(record.note)}),
    ...(record.commentThread === undefined ? {} : {commentThread: decodeDocumentCommentThread(record.commentThread, budget)}),
  });
}
