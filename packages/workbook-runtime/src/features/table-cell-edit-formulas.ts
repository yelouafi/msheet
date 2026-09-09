import {getSpreadsheetTableDataBodyBounds} from "@msheet/core/tables";
import {isCoordInBounds} from "@msheet/core/bounds";
import {translateFormulaReferences} from "@msheet/formula-language";
import type {AuthoredCell, AuthoredTable} from "../model/workbook";
import {readStoredCell, type CellStore, type CellChange} from "../internal/cell-store";
import {ownData, type Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import type {CalculationBudget} from "../model/calculation-limits";
import {prepareTableColumnFormula} from "./table-column-formula";

/** Infer each column once from the complete canonical input set. Earlier
 * formula cells follow the final template; literal cells remain overrides. */
export function prepareTableCellEditFormulas(table: Immutable<AuthoredTable>, inputCells: CellStore<AuthoredCell>,
  coords: readonly {readonly row: number; readonly col: number}[], budget: CalculationBudget) {
  const body = getSpreadsheetTableDataBodyBounds(table);
  let next = table, cells = inputCells;
  const changes: CellChange<AuthoredCell>[] = [];
  if (!body) return {table, cells, changes};
  const groups = new Map<number, {formula?: string; formulaRows: Set<number>; literalRows: Set<number>}>();
  const seen = new Set<string>();
  for (const coord of coords) {
    budget.charge("maxCellReads", 1);
    if (!isCoordInBounds(body, coord)) continue;
    const key = `${coord.row}:${coord.col}`;
    if (seen.has(key)) continue;
    budget.charge("maxMaterializedCells", 1); seen.add(key);
    const index = coord.col - body.topLeft.col;
    let group = groups.get(index);
    if (!group) {budget.charge("maxMaterializedCells", 1); groups.set(index, group = {formulaRows: new Set(), literalRows: new Set()});}
    const stored = readStoredCell<AuthoredCell>(inputCells, coord.row, coord.col), content = stored.present ? stored.value.content : undefined;
    budget.charge("maxMaterializedCells", 1);
    if (content?.kind === "formula" && content.formula.trim().slice(1).trim()) {
      budget.charge("maxExpressionSteps", content.formula.length);
      group.formula = translateFormulaReferences(content.formula, body.topLeft.row - coord.row, 0);
      group.formulaRows.add(coord.row);
    } else group.literalRows.add(coord.row);
  }
  for (const [index, group] of groups) {
    const column = next.columns[index];
    let formula = group.formula ?? column.calculatedFormula;
    if (!formula) continue;
    const overrides: Record<number, true> = {};
    if (formula === column.calculatedFormula) for (const row in column.calculatedFormulaOverrides) {
      budget.charge("maxCellReads", 1);
      if (Object.hasOwn(column.calculatedFormulaOverrides, row)) {budget.charge("maxMaterializedCells", 1); overrides[Number(row)] = true;}
    }
    for (const row of group.formulaRows) {budget.charge("maxCellReads", 1); delete overrides[row];}
    for (const row of group.literalRows) {budget.charge("maxMaterializedCells", 1); overrides[row] = true;}
    const keys = Object.keys(overrides);
    budget.charge("maxMaterializedCells", keys.length + next.columns.length + 1);
    if (!group.formula && keys.length === body.bottomRight.row - body.topLeft.row + 1) formula = undefined;
    const {calculatedFormulaOverrides: _oldOverrides, ...rest} = column;
    const staged = ownData({...next, columns: next.columns.map((value, at) => at === index
      ? {...rest, ...(keys.length ? {calculatedFormulaOverrides: overrides} : {})} : value)});
    const result = prepareTableColumnFormula(staged, cells, column.id, formula ?? null, "preserve", budget);
    cells = result.cells; next = result.table;
    budget.charge("maxMaterializedCells", result.changes.length);
    changes.push(...result.changes);
  }
  return {table: equalData(next, table) ? table : next, cells, changes};
}
