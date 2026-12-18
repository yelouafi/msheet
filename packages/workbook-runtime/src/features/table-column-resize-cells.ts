import {promoteAndSettle} from "../model/rich-cell-text";
import {readAuthoredFormat, axisBaseAt, type AuthoredFormatSource} from "./authored-format-base";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import { normalizeBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableTotalRowIndex } from "@msheet/core/tables";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { CellEditor, storedCellsInRange, type CellStore } from "../internal/cell-store";
import {equalLiteralText} from "../model/equal-literal-text";
import { equalData } from "../internal/equal-data";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Cell ownership for a right-edge resize, after placement validation. Existing
 * body inputs remain worksheet-owned. Departing totals release their content;
 * newly admitted headers become canonical text and new totals begin blank.
 * Retained columns, cell presentation and annotations are not rewritten. */
export function prepareTableColumnResizeCells(previous: Immutable<SpreadsheetTable>, next: Immutable<SpreadsheetTable>,
  cells: CellStore<AuthoredCell>, budget: CalculationBudget, axes: Pick<AuthoredFormatSource, "rowFormats" | "columnFormats"> = {}) {
  const oldBounds = normalizeBounds(previous.range), bounds = normalizeBounds(next.range);
  if (previous.id !== next.id || previous.sheetId !== next.sheetId || previous.hasHeaders !== next.hasHeaders
    || Boolean(previous.showTotals) !== Boolean(next.showTotals) || !equalData(oldBounds.topLeft, bounds.topLeft)
    || oldBounds.bottomRight.row !== bounds.bottomRight.row
    || previous.columns.length !== oldBounds.bottomRight.col - oldBounds.topLeft.col + 1
    || next.columns.length !== bounds.bottomRight.col - bounds.topLeft.col + 1
    || previous.columns.slice(0, next.columns.length).some((column, index) => !equalData(column, next.columns[index]))
    || next.columns.some((column, index) => column.index !== index))
    throw new TypeError("Column resizing must retain row geometry and surviving column definitions.");
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  const totalRow = getSpreadsheetTableTotalRowIndex(previous);
  const clearTotal = (col: number, cell: Immutable<AuthoredCell>) => {
    budget.charge("maxMaterializedCells", 1);
    const {content: _content, ...metadata} = cell;
    if (Object.keys(metadata).length) editor.set(totalRow!, col, {...metadata, content: {kind: "literal", input: "", value: null}});
    else editor.delete(totalRow!, col);
  };
  if (totalRow !== null && oldBounds.bottomRight.col !== bounds.bottomRight.col) {
    const left = Math.min(oldBounds.bottomRight.col, bounds.bottomRight.col) + 1;
    const right = Math.max(oldBounds.bottomRight.col, bounds.bottomRight.col);
    for (const [, col, cell] of storedCellsInRange<AuthoredCell>(cells, totalRow, left, totalRow, right)) {
      budget.charge("maxCellReads", 1);
      clearTotal(col, cell);
    }
  }
  for (const column of next.columns.slice(previous.columns.length)) {
    budget.charge("maxCellReads", 1);
    if (column.calculatedFormula || column.total || column.calculatedFormulaOverrides)
      throw new TypeError("New resize columns must not carry unprepared formulas or totals.");
    if (!next.hasHeaders) continue;
    const col = bounds.topLeft.col + column.index;
    const previousCell = editor.read(bounds.topLeft.row, col);
    const content = {kind: "literal" as const, input: column.name, value: column.name, source: {kind: "text" as const}};
    if (previousCell.present && equalLiteralText(previousCell.value.content, content)) continue;
    budget.charge("maxMaterializedCells", 1);
    const record = {...(previousCell.present ? previousCell.value : {}), content};
    if (previousCell.present && previousCell.value.content.kind === "literal" && previousCell.value.content.runs) {
      const source = {cells, ...axes}, base = readAuthoredFormat(source, bounds.topLeft.row, col, previousCell);
      const {promoted, settled} = promoteAndSettle(previousCell.value.content, base, axisBaseAt(source, bounds.topLeft.row, col));
      const format = equalData(promoted, base) ? previousCell.value.format : settled;
      if (format) record.format = format; else delete record.format;
    }
    editor.set(bounds.topLeft.row, col, record);
  }
  return editor.finish();
}
