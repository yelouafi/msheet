import {PackedCellCodec} from "../internal/packed-cell-codec";
import { normalizeBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableDataBodyBounds, getSpreadsheetTableTotalRowIndex } from "@msheet/core/tables";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { translateFormulaReferences } from "@msheet/formula-language";
import { CellEditor, storedCellsInRange, type CellStore } from "../internal/cell-store";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Stage row-resize content from one source. Placement must be checked first.
 * Existing body rows and cells released to the worksheet retain their inputs;
 * only displaced totals and newly admitted calculated-column cells are written. */
export function prepareTableRowResizeCells(previous: Immutable<SpreadsheetTable>, next: Immutable<SpreadsheetTable>,
  cells: CellStore<AuthoredCell>, newRowsPolicy: "preserve" | "replace", budget: CalculationBudget) {
  const oldBounds = normalizeBounds(previous.range), bounds = normalizeBounds(next.range);
  if (previous.id !== next.id || previous.sheetId !== next.sheetId || previous.hasHeaders !== next.hasHeaders || Boolean(previous.showTotals) !== Boolean(next.showTotals)
    || !equalData(oldBounds.topLeft, bounds.topLeft) || oldBounds.bottomRight.col !== bounds.bottomRight.col
    || previous.columns.length !== next.columns.length || next.columns.some((column, index) => column.id !== previous.columns[index].id
      || column.index !== previous.columns[index].index || column.calculatedFormula !== previous.columns[index].calculatedFormula))
    throw new TypeError("Row resizing must retain column ownership and formula bases.");
  if (newRowsPolicy !== "preserve" && newRowsPolicy !== "replace") throw new TypeError("Expected a new-row content policy.");
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  const oldTotal = getSpreadsheetTableTotalRowIndex(previous), newTotal = getSpreadsheetTableTotalRowIndex(next);
  if (oldTotal !== null && oldTotal !== newTotal) {
    for (const [, col, cell] of storedCellsInRange<AuthoredCell>(cells, oldTotal, oldBounds.topLeft.col, oldTotal, oldBounds.bottomRight.col)) {
      budget.charge("maxCellReads", 1);
      budget.charge("maxMaterializedCells", 1);
      const {content: _content, ...metadata} = cell;
      if (!Object.keys(metadata).length) editor.delete(oldTotal, col);
      else editor.set(oldTotal, col, {...metadata, content: {kind: "literal", input: "", value: null}});
    }
  }
  const oldBody = getSpreadsheetTableDataBodyBounds(previous), body = getSpreadsheetTableDataBodyBounds(next);
  let metadataChanged = false;
  const columns = next.columns.map(column => {
    budget.charge("maxCellReads", 1);
    if (!body || !column.calculatedFormula) return column;
    const first = Math.max(body.topLeft.row, (oldBody?.bottomRight.row ?? body.topLeft.row - 1) + 1);
    let overrides: Record<number, true> | undefined;
    for (let row = first; row <= body.bottomRight.row; row++) {
      budget.charge("maxCellReads", 1);
      budget.charge("maxDependencyEdges", 1);
      const col = body.topLeft.col + column.index;
      const expected = {kind: "formula" as const, formula: translateFormulaReferences(column.calculatedFormula, row - body.topLeft.row, 0)};
      const existing = editor.read(row, col);
      const content = existing.present ? existing.value.content : undefined;
      const hasContent = content !== undefined && (content.kind === "formula" || content.input !== "" || content.value !== null);
      if (newRowsPolicy === "preserve" && hasContent && !equalData(content, expected)) {
        budget.charge("maxMaterializedCells", 1);
        overrides ??= {...column.calculatedFormulaOverrides};
        overrides[row] = true;
      } else if (!equalData(content, expected)) {
        budget.charge("maxMaterializedCells", 1);
        editor.set(row, col, {...(existing.present ? existing.value : {}), content: expected});
      }
    }
    if (!overrides || equalData(overrides, column.calculatedFormulaOverrides ?? {})) return column;
    metadataChanged = true;
    return ownData({...column, calculatedFormulaOverrides: overrides});
  });
  return {...editor.finish(), table: metadataChanged ? ownData({...next, columns}) : next};
}
