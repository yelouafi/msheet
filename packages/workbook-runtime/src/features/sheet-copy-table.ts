import type { AuthoredTable } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "../internal/owned-data";
import { validateSheetCopyBindingOwners, type SheetCopyBindingOwners } from "./sheet-copy-bindings";
import { rewriteSheetCopyFormula } from "./sheet-copy-formula";

/** Copy authored table semantics at the same coordinates on the destination
 * sheet. Generated header/body/total cells are rebuilt by candidate finalization. */
export function copySheetTable(table: Immutable<AuthoredTable>, destination: {
  readonly id: string; readonly name: string; readonly columnIds: Readonly<Record<string, string>>;
}, owners: SheetCopyBindingOwners, budget: CalculationBudget): Immutable<AuthoredTable> {
  validateSheetCopyBindingOwners(owners, budget);
  if (table.sheetId !== owners.source.id || !destination.id || destination.id === table.id
    || !owners.tables.some(pair => pair.from === table.name && pair.to === destination.name))
    throw new TypeError("Invalid copied table owner.");
  const names = {sheets: [{from: owners.source.name, to: owners.target.name}], tables: owners.tables};
  const formula = (value: string) => rewriteSheetCopyFormula(value, names, budget);
  const ids = new Set<string>();
  budget.charge("maxMaterializedCells", 2 + table.columns.length);
  const columns = table.columns.map(column => {
    budget.charge("maxExpressionSteps", 1 + column.id.length);
    const id = Object.hasOwn(destination.columnIds, column.id) ? destination.columnIds[column.id] : undefined;
    if (!id || id === column.id || ids.has(id)) throw new TypeError("Invalid copied table column identity.");
    budget.charge("maxMaterializedCells", 1);
    ids.add(id);
    return {...column, id,
      ...(column.calculatedFormula === undefined ? {} : {calculatedFormula: formula(column.calculatedFormula)}),
      ...(column.total?.customFormula === undefined ? {} : {total: {...column.total, customFormula: formula(column.total.customFormula)}}),
      ...(column.totalOverride?.kind !== "formula" ? {} : {totalOverride: {kind: "formula" as const, formula: formula(column.totalOverride.formula)}}),
    };
  });
  const range = table.range.sheet?.toUpperCase() === owners.source.name.toUpperCase()
    ? {...table.range, sheet: owners.target.name} : table.range;
  return ownData({...table, id: destination.id, name: destination.name, sheetId: owners.target.id, range, columns});
}
