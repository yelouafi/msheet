import {PackedCellCodec} from "../internal/packed-cell-codec";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { getSpreadsheetTableDataBodyBounds } from "@msheet/core/tables";
import { normalizeBounds } from "@msheet/core/bounds";
import { translateFormulaReferences } from "@msheet/formula-language";
import { CellEditor, type CellStore, type CellChange } from "../internal/cell-store";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Explicit column-wide authorship. Formula coordinates are based on the first
 * data row. Removing the definition retains the current authored cell inputs. */
export function prepareTableColumnFormula(table: Immutable<SpreadsheetTable>, cells: CellStore<AuthoredCell>,
  columnId: string, formula: string | null, overridePolicy: "preserve" | "replace", budget: CalculationBudget): {
    readonly table: Immutable<SpreadsheetTable>;
    readonly cells: CellStore<AuthoredCell>;
    readonly changes: readonly CellChange<AuthoredCell>[];
  } {
  if (typeof columnId !== "string" || (overridePolicy !== "preserve" && overridePolicy !== "replace")) throw new TypeError("Invalid calculated-column request.");
  const index = table.columns.findIndex(column => column.id === columnId);
  if (index < 0) throw new TypeError("The table column does not exist.");
  if (formula !== null && (typeof formula !== "string" || !formula.trim().startsWith("=") || !formula.trim().slice(1).trim()))
    throw new TypeError("Expected a canonical column formula or null.");
  const canonical = formula?.trim() ?? null, column = table.columns[index];
  const bounds = normalizeBounds(table.range);
  if (!Number.isSafeInteger(column.index) || column.index < 0 || column.index > bounds.bottomRight.col - bounds.topLeft.col)
    throw new TypeError("Invalid table column geometry.");
  const {calculatedFormula: _previous, calculatedFormulaOverrides: previousOverrides, ...base} = column;
  const nextColumn = canonical === null ? base : {...base, calculatedFormula: canonical,
    ...(overridePolicy === "preserve" && previousOverrides ? {calculatedFormulaOverrides: previousOverrides} : {})};
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  const body = getSpreadsheetTableDataBodyBounds(table);
  if (canonical !== null && body) {
    const col = body.topLeft.col + column.index;
    for (let row = body.topLeft.row; row <= body.bottomRight.row; row++) {
      budget.charge("maxCellReads", 1);
      if (overridePolicy === "preserve" && previousOverrides?.[row]) continue;
      budget.charge("maxMaterializedCells", 1);
      budget.charge("maxDependencyEdges", 1);
      const content = {kind: "formula" as const, formula: translateFormulaReferences(canonical, row - body.topLeft.row, 0)};
      const previous = editor.read(row, col);
      if (!previous.present || !equalData(previous.value.content, content)) editor.set(row, col, {...(previous.present ? previous.value : {}), content});
    }
  }
  const changed = editor.finish();
  return {...changed, table: equalData(nextColumn, column) ? table : ownData({...table,
    columns: table.columns.map((value, at) => at === index ? nextColumn : value)})};
}

/** Ordinary cell edits do not redefine a calculated column. Actual final writes
 * create row overrides unless the authored input matches the column formula. */
export function prepareTableFormulaOverrides(tables: Readonly<Record<string, Immutable<SpreadsheetTable>>>, sheetId: string,
  changes: readonly CellChange<AuthoredCell>[], budget: CalculationBudget) {
  let changed = false;
  const next = {...tables};
  for (const [id, table] of Object.entries(tables)) {
    budget.charge("maxCellReads", 1);
    if (table.sheetId !== sheetId) continue;
    const body = getSpreadsheetTableDataBodyBounds(table);
    if (!body) continue;
    const columns = table.columns.map(column => {
      if (!column.calculatedFormula) return column;
      let overrides: Record<number, true> | undefined;
      for (const change of changes) {
        budget.charge("maxCellReads", 1);
        if (change.col !== body.topLeft.col + column.index || change.row < body.topLeft.row || change.row > body.bottomRight.row) continue;
        budget.charge("maxDependencyEdges", 1);
        const expected = translateFormulaReferences(column.calculatedFormula, change.row - body.topLeft.row, 0);
        const content = change.after.present ? change.after.value.content : undefined;
        const overridden = content?.kind !== "formula" || content.formula !== expected;
        if (Boolean((overrides ?? column.calculatedFormulaOverrides)?.[change.row]) === overridden) continue;
        budget.charge("maxMaterializedCells", 1);
        overrides ??= {...column.calculatedFormulaOverrides};
        if (overridden) overrides[change.row] = true; else delete overrides[change.row];
      }
      if (!overrides || equalData(overrides, column.calculatedFormulaOverrides ?? {})) return column;
      const {calculatedFormulaOverrides: _removed, ...rest} = column;
      return ownData({...rest, ...(Object.keys(overrides).length ? {calculatedFormulaOverrides: overrides} : {})});
    });
    if (columns.every((column, index) => column === table.columns[index])) continue;
    changed = true;
    next[id] = ownData({...table, columns});
  }
  return changed ? ownData(next) : tables;
}
