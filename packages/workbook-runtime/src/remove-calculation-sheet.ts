import type { CalculationDependencies } from "./model/calculation-dependencies";
import type { WorkbookCalculation } from "./model/workbook";
import { ownData, type Immutable } from "./internal/owned-data";
import { storedCells } from "./internal/cell-store";
import { updateReadIndex } from "./internal/read-index";

/** Root assembly helper. Delete owners, not read targets: surviving dynamic
 * references to the deleted sheet's name must remain indexed. */
export function removeCalculationSheet(current: Immutable<WorkbookCalculation>, sheetId: string, removedPivots: readonly string[]): Immutable<WorkbookCalculation> {
  let readIndex = current.readIndex;
  for (const [row, col, dependencies] of storedCells<CalculationDependencies>(current.dependencies[sheetId] ?? null)) {
    readIndex = updateReadIndex(readIndex, {sheetId, row, col}, dependencies, undefined);
  }
  function withoutSheet<T>(map: Readonly<Record<string, T>>): Readonly<Record<string, T>> {
    const {[sheetId]: _removed, ...remaining} = map;
    return remaining;
  }
  const pivots = {...current.pivots};
  for (const id of removedPivots) delete pivots[id];
  return ownData({formulaEvaluations: withoutSheet(current.formulaEvaluations), tableDefinitions: current.tableDefinitions, cells: withoutSheet(current.cells), programs: withoutSheet(current.programs),
    dependencies: withoutSheet(current.dependencies), volatileFormulas: withoutSheet(current.volatileFormulas),
    spillAnchors: withoutSheet(current.spillAnchors), filteredRows: withoutSheet(current.filteredRows), generated: withoutSheet(current.generated), readIndex, pivots});
}
