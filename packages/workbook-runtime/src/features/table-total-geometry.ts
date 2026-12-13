import {PackedCellCodec} from "../internal/packed-cell-codec";
import { doBoundsIntersect, normalizeBounds } from "@msheet/core/bounds";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { CellEditor, storedCellsInRange, type CellStore } from "../internal/cell-store";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredCell, AuthoredSheet, CalculatedCell } from "../model/workbook";
import type { GeneratedSheet } from "../model/generated-sheet";
import type { CalculationBudget } from "../model/calculation-limits";

/** Claim/release one table-owned row, without shifting worksheet coordinates.
 * Existing authored metadata stays with its cell when total content is cleared. */
export function prepareTableTotalGeometry(table: Immutable<SpreadsheetTable>, visible: boolean, input: {
  readonly sheet: Immutable<Pick<AuthoredSheet, "gridRows" | "gridCols" | "cells" | "merges">>;
  readonly tables: readonly Immutable<SpreadsheetTable>[];
  readonly calculated: CellStore<CalculatedCell>;
  readonly generated?: Immutable<GeneratedSheet>;
}, budget: CalculationBudget) {
  if (typeof visible !== "boolean") throw new TypeError("Expected totals visibility.");
  const editor = new CellEditor<AuthoredCell>(input.sheet.cells, new PackedCellCodec<AuthoredCell>());
  if (Boolean(table.showTotals) === visible) return {...editor.finish(), table};
  const bounds = normalizeBounds(table.range), row = bounds.bottomRight.row + (visible ? 1 : 0);
  const bottom = bounds.bottomRight.row + (visible ? 1 : -1);
  if (!Number.isSafeInteger(bottom) || bottom < bounds.topLeft.row || bottom >= input.sheet.gridRows
    || bounds.topLeft.row < 0 || bounds.topLeft.col < 0 || bounds.bottomRight.col >= input.sheet.gridCols)
    throw new TypeError("Totals geometry must retain an in-grid table range.");
  const strip = {topLeft: {row, col: bounds.topLeft.col}, bottomRight: {row, col: bounds.bottomRight.col}};
  if (visible) {
    for (const other of input.tables) {
      budget.charge("maxCellReads", 1);
      if (other.id !== table.id && other.sheetId === table.sheetId && doBoundsIntersect(strip, normalizeBounds(other.range))) throw new TypeError("Totals row overlaps another table.");
    }
    for (const range of [...Object.values(input.sheet.merges), ...(input.generated?.regions ?? []).map(region => region.range)]) {
      budget.charge("maxCellReads", 1);
      if (doBoundsIntersect(strip, normalizeBounds(range))) throw new TypeError("Totals row overlaps merged or generated cells.");
    }
    for (const [, , cell] of storedCellsInRange(input.calculated, row, bounds.topLeft.col, row, bounds.bottomRight.col)) {
      budget.charge("maxCellReads", 1);
      if (cell.spill) throw new TypeError("Totals row overlaps a spilled array.");
    }
  }
  for (const [, col, cell] of storedCellsInRange<AuthoredCell>(input.sheet.cells, row, bounds.topLeft.col, row, bounds.bottomRight.col)) {
    budget.charge("maxCellReads", 1);
    if (visible) {
      if (cell.content.kind === "formula" || cell.content.input !== "" || cell.content.value !== null) throw new TypeError("Totals row contains authored content.");
    } else {
      budget.charge("maxMaterializedCells", 1);
      const {content: _content, ...metadata} = cell;
      if (!Object.keys(metadata).length) editor.delete(row, col);
      else editor.set(row, col, {...metadata, content: {kind: "literal", input: "", value: null}});
    }
  }
  const {showTotals: _previous, ...rest} = table;
  const next = ownData({...rest, range: {start: bounds.topLeft, end: {...bounds.bottomRight, row: bottom}}, ...(visible ? {showTotals: true} : {})});
  return {...editor.finish(), table: next};
}
