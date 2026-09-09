import type { SheetObject } from "../model/chart";
import type { CellShift } from "../internal/cell-shift";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Preserve pixel placement and payload. Deleted slicer anchors remain at the
 * deletion boundary; other deleted anchors retire their object. */
export function prepareCellShiftObjectAnchors(current: Readonly<Record<string, Immutable<SheetObject>>>,
  sheetId: string, shift: CellShift, budget: CalculationBudget) {
  const objects: Record<string, Immutable<SheetObject>> = Object.create(null), removedObjectIds: string[] = [];
  let changed = false;
  for (const [id, object] of Object.entries(current)) {
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    if (object.sheetId !== sheetId) {objects[id] = object; continue;}
    let cell = shift.mapCoordinate(object.anchor.cell);
    if (!cell && shift.kind === "insert") throw new TypeError("Cell insertion would discard a sheet object.");
    if (!cell && object.kind === "slicer") cell = {...object.anchor.cell, [shift.axis]: Math.min(shift.index, shift.size - 1)};
    if (!cell) {budget.charge("maxMaterializedCells", 1); removedObjectIds.push(id); changed = true; continue;}
    if (equalData(cell, object.anchor.cell)) {objects[id] = object; continue;}
    changed = true; objects[id] = ownData({...object, anchor: {...object.anchor, cell}});
  }
  return {objects: changed ? ownData(objects) : current, removedObjectIds: ownData(removedObjectIds)};
}
