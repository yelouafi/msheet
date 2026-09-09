import type {CellHyperlink} from "../model/cell";
import {ownData, type Immutable} from "../internal/owned-data";
import {unionRuleRanges} from "../internal/row-range-permutation";
import type {CalculationBudget} from "../model/calculation-limits";
import {moveDirectRangeReference, type DirectRangeMove} from "./move-direct-reference";

export function moveCellHyperlink(link: Immutable<CellHyperlink> | undefined, move: DirectRangeMove,
  budget: CalculationBudget): Immutable<CellHyperlink> | undefined {
  if (link?.kind !== "range" || link.sheetId !== move.sourceSheetId) return link;
  if (link.range !== undefined) {
    const projected = moveDirectRangeReference(link, move, budget);
    return projected === link ? link : ownData({...link, ...projected});
  }
  const projected = link.areas.map(range => moveDirectRangeReference({sheetId: link.sheetId, range}, move, budget));
  if (projected.some(item => item.sheetId !== projected[0].sheetId))
    throw new TypeError("A moved hyperlink cannot target areas on different worksheets.");
  const areas = unionRuleRanges(projected.map(item => ({start: {...item.range.start}, end: {...item.range.end}})), budget);
  return ownData({...link, sheetId: projected[0]?.sheetId ?? link.sheetId, areas});
}
