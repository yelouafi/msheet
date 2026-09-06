import type { SheetObject } from "../model/chart";

import type { AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Anchor geometry only; chart references and Pivot/slicer source owners settle
 * separately. Surviving objects retain their exact payload and display geometry. */
export function prepareStructuralObjectAnchors(current: Readonly<Record<string, Immutable<SheetObject>>>,
  sheetId: string, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  const objects: Record<string, Immutable<SheetObject>> = Object.create(null), removedObjectIds: string[] = [];
  let changed = false;
  for (const id in current) {
    if (!Object.hasOwn(current, id)) continue;
    budget.charge("maxCellReads", 1);
    budget.charge("maxMaterializedCells", 1);
    const object = current[id];
    if (object.sheetId !== sheetId) {objects[id] = object; continue;}
    let destination = splice.mapIndex(object.anchor.cell[axis]);
    if (destination === null && object.kind === "slicer") destination = Math.min(splice.index, splice.nextSize - 1);
    if (destination === null) {removedObjectIds.push(id); changed = true; continue;}
    if (destination === object.anchor.cell[axis]) {objects[id] = object; continue;}
    changed = true;
    objects[id] = ownData({...object, anchor: {...object.anchor, cell: {...object.anchor.cell, [axis]: destination}}});
  }
  return {objects: changed ? ownData(objects) : current, removedObjectIds: ownData(removedObjectIds)};
}
