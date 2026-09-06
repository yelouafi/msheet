import type { WorksheetOutlineGroup } from "@msheet/core/types";
import type { AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import { decodeDocumentOutline } from "./document-outline";
import type { CalculationBudget } from "../model/calculation-limits";

/** Deletion may make strict ancestors identical. Keep the outer identity and
 * combine collapse state so surviving rows do not unexpectedly become visible. */
export function prepareStructuralOutlines(current: readonly Immutable<WorksheetOutlineGroup>[], splice: AxisSplice,
  budget: CalculationBudget) {
  decodeDocumentOutline(current, splice.size, budget);
  const projected = new Map<string, {group: Immutable<WorksheetOutlineGroup>; span: number; index: number}>();
  for (let index = 0; index < current.length; index++) {
    budget.charge("maxCellReads", 1);
    const group = current[index], interval = splice.mapInterval(group.start, group.end);
    if (!interval) continue;
    budget.charge("maxMaterializedCells", 1);
    const [start, end] = interval, key = `${start}:${end}`, span = group.end - group.start;
    const previous = projected.get(key);
    const next = start === group.start && end === group.end ? group : ownData({...group, start, end});
    if (!previous) {projected.set(key, {group: next, span, index}); continue;}
    const winner = span > previous.span ? {group: next, span, index} : previous;
    projected.set(key, {...winner, group: ownData({...winner.group, collapsed: previous.group.collapsed || group.collapsed})});
  }
  budget.charge("maxMaterializedCells", projected.size);
  const result = [...projected.values()].sort((a, b) => {
    budget.charge("maxDependencyEdges", 1);
    return a.index - b.index;
  }).map(value => value.group);
  decodeDocumentOutline(result, splice.nextSize, budget);
  return equalData(result, current) ? current : ownData(result);
}
