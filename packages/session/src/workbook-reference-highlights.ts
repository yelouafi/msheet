import {ownData, type Immutable} from "@msheet/core/owned-data";
import {normalizeBounds} from "@msheet/core/bounds";
import {isCellCoordinate} from "@msheet/core/cell-address";
import type {CellCoord, CellRange} from "@msheet/core/types";
import {resolveFormulaDialect} from "@msheet/formula/dialect";
import {CalculationLimitError} from "@msheet/workbook-runtime";
import type {WorkbookSnapshot} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {
  getWorkbookFormulaReferencesReadModel,
  type WorkbookFormulaReferencesReadModel,
} from "./workbook-formula-references";
import {formatConditionalFormatRanges} from "./conditional-format-ranges";
import {getWorkbookChartReferenceHighlightsReadModel} from "./workbook-chart-reference-highlights";

export type WorkbookConditionalFormatReferenceDraft =
  {readonly target: "applyRange"; readonly ranges: readonly Immutable<CellRange>[]}
  | {readonly target: "formulaInput"; readonly input: string};

export type WorkbookConditionalFormatReference =
  {readonly sheetId: string; readonly cell: Readonly<CellCoord>} & WorkbookConditionalFormatReferenceDraft;

export function captureWorkbookConditionalFormatReference(workbook: WorkbookSnapshot, source: WorkbookConditionalFormatReference) {
  const sheet = workbook.sheets.find(sheet => sheet.id === source.sheetId);
  if (!sheet || sheet.visibility !== "visible") throw new RangeError("Reference worksheet is unavailable.");
  const valid = (cell: Readonly<CellCoord>) => cell && [cell.row, cell.col].every(value => Number.isSafeInteger(value) && value >= 0)
    && cell.row < sheet.rows && cell.col < sheet.columns;
  if (!valid(source.cell)) throw new RangeError("Reference origin is outside the worksheet.");
  if (source.target === "formulaInput") {
    if (typeof source.input !== "string") throw new TypeError("Expected reference formula input.");
    return ownData({sheetId: source.sheetId, cell: source.cell, target: source.target, input: source.input});
  }
  if (source.target !== "applyRange" || !Array.isArray(source.ranges)) throw new TypeError("Expected reference ranges.");
  const ranges = source.ranges.map(range => {
    if (!range || range.sheet !== undefined || !range.start || !range.end
      || !isCellCoordinate(range.start.row, range.start.col) || !isCellCoordinate(range.end.row, range.end.col)) throw new RangeError("Reference range is outside the worksheet.");
    const bounds = normalizeBounds(range);
    return {start: bounds.topLeft, end: bounds.bottomRight};
  });
  return ownData({sheetId: source.sheetId, cell: source.cell, target: source.target, ranges});
}

/** Cell editing takes precedence. Panel references retain their own worksheet
 * identity across navigation and remain transient session state. */
export function getWorkbookReferenceHighlightsReadModel(snapshot: WorkbookSessionSnapshot): WorkbookFormulaReferencesReadModel | ReturnType<typeof getWorkbookChartReferenceHighlightsReadModel> {
  const editing = getWorkbookFormulaReferencesReadModel(snapshot);
  if (editing.status === "calculationLimit" || (editing.status === "available" && editing.refs.length)) return editing;
  if (snapshot.chartReference) return getWorkbookChartReferenceHighlightsReadModel(snapshot, snapshot.chartReference);
  const source = snapshot.conditionalFormatReference;
  if (!source) return editing;
  const sheet = snapshot.workbook.sheets.find(sheet => sheet.id === source.sheetId && sheet.visibility === "visible");
  if (!sheet || source.cell.row >= sheet.rows || source.cell.col >= sheet.columns) return Object.freeze({status: "inactive"});
  const input = source.target === "formulaInput" ? source.input
    : "=" + formatConditionalFormatRanges(source.ranges, resolveFormulaDialect(snapshot.workbook.settings).argumentSeparator);
  try {
    const refs = snapshot.workbook.formulaReferences(source.sheetId, source.cell, input);
    return ownData({status: "available" as const, refs: refs.map(ref => ({...ref, sheet: ref.sheet ?? sheet.name}))});
  } catch (error) {
    if (error instanceof CalculationLimitError) return Object.freeze({status: "calculationLimit"});
    throw error;
  }
}
