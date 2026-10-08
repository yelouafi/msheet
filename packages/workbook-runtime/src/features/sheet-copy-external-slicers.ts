import type { SheetObject } from "../model/chart";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "../internal/owned-data";

/** External controls stay connected when copied reports still share their source.
 * Controls copied with the sheet and reports acquiring a new source are handled
 * separately; neither can be connected by extending the original control here. */
export function copySheetExternalSlicerConnections(objects: Readonly<Record<string, Immutable<SheetObject>>>,
  mapping: {readonly objects: Readonly<Record<string, string>>; readonly pivots: Readonly<Record<string, string>>},
  reports: Readonly<Record<string, {readonly sourceId: string}>>, budget: CalculationBudget) {
  const changed: Record<string, Immutable<SheetObject>> = Object.create(null);
  for (const object of Object.values(objects)) {
    budget.charge("maxCellReads", 1);
    if (object.kind !== "slicer" || Object.hasOwn(mapping.objects, object.id)) continue;
    const added: string[] = [];
    for (const id of object.slicer.pivotTableIds) {
      budget.charge("maxDependencyEdges", 1);
      const copied = Object.hasOwn(mapping.pivots, id) ? mapping.pivots[id] : undefined;
      if (!copied) continue;
      const report = Object.hasOwn(reports, copied) ? reports[copied] : undefined;
      if (!report) throw new TypeError("Missing copied slicer report.");
      if (report.sourceId !== object.slicer.sourceId) continue;
      budget.charge("maxMaterializedCells", 1);
      added.push(copied);
    }
    if (!added.length) continue;
    budget.charge("maxMaterializedCells", 1 + object.slicer.pivotTableIds.length + added.length);
    changed[object.id] = ownData({...object, slicer: {...object.slicer,
      pivotTableIds: [...object.slicer.pivotTableIds, ...added]}});
  }
  return ownData(changed);
}
