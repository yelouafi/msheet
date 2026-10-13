import {PackedCellCodec} from "../internal/packed-cell-codec";
import { getSpreadsheetTableDataBodyBounds } from "@msheet/core/tables";
import { translateFormulaReferences } from "@msheet/formula-language";
import type { AuthoredCell, AuthoredTable } from "../model/workbook";
import { CellEditor, type CellStore } from "../internal/cell-store";
import type { AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Receives relocated, reference-rewritten authored cells and settled templates.
 * Surviving cells remain authoritative, including explicit blanks. Only newly
 * inserted body rows receive generated calculated-column formulas. */
export function prepareStructuralTableCells(table: Immutable<AuthoredTable>, cells: CellStore<AuthoredCell>,
  targetSheetId: string, axis: "row" | "col", splice: Pick<AxisSplice, "kind" | "index" | "count">, budget: CalculationBudget) {
  return prepareTableCalculatedCells(table, cells,
    table.sheetId === targetSheetId && axis === "row" && splice.kind === "insert"
      ? {start: splice.index, end: splice.index + splice.count - 1} : undefined, budget);
}

/** Preserve relocated instances and explicit blanks; generate only body rows
 * explicitly admitted by the current insertion participant. */
export function prepareTableCalculatedCells(table: Immutable<AuthoredTable>, cells: CellStore<AuthoredCell>,
  insertedRows: {readonly start: number; readonly end: number} | undefined, budget: CalculationBudget) {
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>()), body = getSpreadsheetTableDataBodyBounds(table);
  budget.charge("maxMaterializedCells", table.columns.length);
  const columns = table.columns.map(column => {
    if (column.calculatedFormula === undefined) return column;
    const overrides: Record<number, true> = Object.create(null);
    if (body) for (let row = body.topLeft.row; row <= body.bottomRight.row; row++) {
      budget.charge("maxCellReads", 1);
      budget.charge("maxExpressionSteps", column.calculatedFormula.length);
      const col = body.topLeft.col + column.index;
      const expected = {kind: "formula" as const, formula: translateFormulaReferences(column.calculatedFormula, row - body.topLeft.row, 0)};
      const existing = editor.read(row, col), content = existing.present ? existing.value.content : undefined;
      const inserted = insertedRows !== undefined && row >= insertedRows.start && row <= insertedRows.end;
      if (inserted) {
        if (content && !equalData(content, expected) && (content.kind === "formula" || content.input !== "" || content.value !== null))
          throw new TypeError("Inserted calculated-column cells already contain authored content.");
        if (!equalData(content, expected)) {
          budget.charge("maxMaterializedCells", 1);
          editor.set(row, col, {...(existing.present ? existing.value : {}), content: expected});
        }
      } else if (!equalData(content, expected)) {
        budget.charge("maxMaterializedCells", 1);
        overrides[row] = true;
      }
    }
    if (equalData(column.calculatedFormulaOverrides ?? {}, overrides)) return column;
    const {calculatedFormulaOverrides: _old, ...rest} = column;
    return ownData({...rest, ...(Object.keys(overrides).length ? {calculatedFormulaOverrides: overrides} : {})});
  });
  return {...editor.finish(), table: equalData(columns, table.columns) ? table : ownData({...table, columns})};
}
