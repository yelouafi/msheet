import type {AuthoredName} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {moveDirectRangeReference, type DirectRangeMove} from "./move-direct-reference";

/** Move direct named targets while preserving lookup scope and storage identity.
 * Formula definitions/caller programs and Pivot result names have separate
 * participants. Broken references must never be resurrected by matching geometry. */
export function moveNameTargets(names: Readonly<Record<string, Immutable<AuthoredName>>>, move: DirectRangeMove,
  budget: CalculationBudget) {
  const result: Record<string, Immutable<AuthoredName>> = Object.create(null);
  let changed = false;
  for (const key in names) {
    if (!Object.hasOwn(names, key)) continue;
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    const name = names[key]; result[key] = name;
    if (name.refersTo !== undefined || name.source || name.referenceError || name.sheetId !== move.sourceSheetId) continue;
    const reference = {sheetId: name.sheetId, range: {start: name.start, end: name.end}};
    const next = moveDirectRangeReference(reference, move, budget);
    if (next === reference) continue;
    if (next.sheetId === name.sheetId && next.range.start.row === name.start.row && next.range.start.col === name.start.col
      && next.range.end.row === name.end.row && next.range.end.col === name.end.col) continue;
    result[key] = ownData({...name, sheetId: next.sheetId, start: next.range.start, end: next.range.end});
    changed = true;
  }
  return changed ? ownData(result) : names;
}
