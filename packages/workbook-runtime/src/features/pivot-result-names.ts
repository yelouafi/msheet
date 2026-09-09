import type { CellCoord, NamedRange } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Follow durable Pivot identity before formulas resolve names. No mutation or
 * calculation capability is exposed to this participant. Empty results retain
 * the last rectangle; removing the owner removes its names. */
export function preparePivotResultNames(
  names: Readonly<Record<string, Immutable<NamedRange>>>,
  pivots: Readonly<Record<string, {readonly sheetId: string; readonly anchor: Immutable<CellCoord>}>>,
  results: Readonly<Record<string, {readonly layout: {readonly width: number; readonly height: number}}>>,
  budget: CalculationBudget,
) {
  let next: Record<string, Immutable<NamedRange>> | undefined;
  function edit() {
    if (!next) {
      budget.charge("maxMaterializedCells", Object.keys(names).length);
      next = {...names};
    }
    return next;
  }
  for (const [key, name] of Object.entries(names)) {
    budget.charge("maxCellReads", 1);
    if (!name.source || name.referenceError === "#REF!") continue;
    const id = name.source.pivotTableId;
    if (!Object.hasOwn(pivots, id)) {
      delete edit()[key];
      continue;
    }
    if (!Object.hasOwn(results, id)) throw new TypeError("Pivot-backed name has no retained result.");
    const pivot = pivots[id], {width, height} = results[id].layout;
    if (!width || !height) continue;
    const end = {row: pivot.anchor.row + height - 1, col: pivot.anchor.col + width - 1};
    if (name.sheetId === pivot.sheetId && name.start.row === pivot.anchor.row && name.start.col === pivot.anchor.col
      && name.end.row === end.row && name.end.col === end.col) continue;
    budget.charge("maxMaterializedCells", 1);
    edit()[key] = ownData({...name, sheetId: pivot.sheetId, start: pivot.anchor, end});
  }
  return next ? ownData(next) : names;
}
