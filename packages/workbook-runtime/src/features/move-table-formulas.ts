import {getSpreadsheetTableDataBodyBounds} from "@msheet/core/tables";
import {translateFormulaReferences} from "@msheet/formula-language";
import type {MoveFormulaReferenceOptions} from "@msheet/formula-language";
import type {AuthoredCell, AuthoredTable} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import {readStoredCell, type CellStore} from "../internal/cell-store";
import {moveCellContent} from "./move-cell-content";

/** Rewrite table-owned definitions, then reconcile every final body cell against
 * its template. An unchanged cell may become an override when only the template
 * changes. Cells remain authoritative; this participant never regenerates them.
 * Table geometry and physical header/total-cell edits require root participants. */
export function moveTableFormulas(table: Immutable<AuthoredTable>, host: {readonly id: string; readonly name: string},
  move: Omit<MoveFormulaReferenceOptions, "referenceHostSheetName" | "outputHostSheetName">,
  cells: CellStore<AuthoredCell>, budget: CalculationBudget) {
  if (table.sheetId !== host.id || !host.name) throw new TypeError("Table move formula host does not match its owner.");
  const rewrite = (formula: string) => {
    const result = moveCellContent({kind: "formula", formula}, {...move, referenceHostSheetName: host.name, outputHostSheetName: host.name}, budget);
    if (result.kind !== "formula") throw new TypeError("Table move lost its formula definition.");
    return result.formula;
  };
  const body = getSpreadsheetTableDataBodyBounds(table);
  budget.charge("maxMaterializedCells", table.columns.length);
  const columns = table.columns.map(column => {
    budget.charge("maxCellReads", 1);
    const calculatedFormula = column.calculatedFormula === undefined ? undefined : rewrite(column.calculatedFormula);
    const total = column.total?.customFormula === undefined ? column.total : {...column.total, customFormula: rewrite(column.total.customFormula)};
    const totalOverride = column.totalOverride?.kind === "formula" ? {...column.totalOverride, formula: rewrite(column.totalOverride.formula)} : column.totalOverride;
    let calculatedFormulaOverrides = column.calculatedFormulaOverrides;
    if (calculatedFormula !== undefined) {
      const overrides: Record<number, true> = Object.create(null);
      if (body) for (let row = body.topLeft.row; row <= body.bottomRight.row; row++) {
        budget.charge("maxCellReads", 1); budget.charge("maxExpressionSteps", calculatedFormula.length);
        const expected = translateFormulaReferences(calculatedFormula, row - body.topLeft.row, 0);
        const actual = readStoredCell(cells, row, body.topLeft.col + column.index);
        if (!actual.present || actual.value.content.kind !== "formula" || actual.value.content.formula !== expected) {
          budget.charge("maxMaterializedCells", 1); overrides[row] = true;
        }
      }
      calculatedFormulaOverrides = Object.keys(overrides).length ? overrides : undefined;
    }
    const {calculatedFormulaOverrides: _previous, ...rest} = column;
    const next = {...rest, ...(calculatedFormula === undefined ? {} : {calculatedFormula}),
      ...(total === undefined ? {} : {total}), ...(totalOverride === undefined ? {} : {totalOverride}),
      ...(calculatedFormulaOverrides === undefined ? {} : {calculatedFormulaOverrides})};
    return equalData(next, column) ? column : ownData(next);
  });
  return equalData(columns, table.columns) ? table : ownData({...table, columns});
}
