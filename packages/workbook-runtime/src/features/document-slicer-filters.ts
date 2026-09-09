import type { SheetObject } from "../model/chart";

import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { createPivotCellValueKey } from "@msheet/pivot";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredPivot } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { restoreDomainData } from "../model/domain-data";

/** Validate two representations of the same durable selection. Use retained
 * filter values, not current source members: a selected member may be retired.
 * Empty selection means include nothing; absent selection means no filter. */
export function validateDocumentSlicerFilters(
  objects: Readonly<Record<string, Immutable<SheetObject>>>,
  pivots: Readonly<Record<string, Immutable<Pick<AuthoredPivot, "id" | "sourceId" | "definition">>>>,
  budget: CalculationBudget, numericBackend: NumericBackend = numberBackend,
) {
  const selected = new Map<string, {keys: Set<string>; pending: Set<string>}>();
  for (const id in objects) {
    if (!Object.hasOwn(objects, id)) continue;
    budget.charge("maxCellReads", 1);
    const object = objects[id];
    if (object.kind !== "slicer" || object.slicer.selectedMemberKeys === undefined) continue;
    const {selectedMemberKeys, pivotTableIds} = object.slicer;
    budget.charge("maxMaterializedCells", selectedMemberKeys.length + pivotTableIds.length);
    selected.set(object.id, {keys: new Set(selectedMemberKeys), pending: new Set(pivotTableIds)});
  }
  for (const id in pivots) {
    if (!Object.hasOwn(pivots, id)) continue;
    budget.charge("maxCellReads", 1);
    const pivot = pivots[id];
    for (const filter of pivot.definition.filters) {
      budget.charge("maxCellReads", 1);
      if (filter.kind !== "slicerItems") continue;
      const object = Object.hasOwn(objects, filter.slicerId) ? objects[filter.slicerId] : undefined;
      const selection = selected.get(filter.slicerId);
      if (!object || object.kind !== "slicer" || !selection || !selection.pending.has(pivot.id)
        || object.slicer.sourceId !== pivot.sourceId || object.slicer.fieldId !== filter.fieldId
        || filter.id !== `pivot-slicer-filter:${object.id}` || filter.mode !== "include") {
        throw new TypeError("Orphaned or inconsistent Pivot slicer filter.");
      }
      budget.charge("maxMaterializedCells", filter.items.length);
      const keys = new Set<string>();
      for (const item of filter.items) {
        budget.charge("maxCellReads", 1);
        const key = createPivotCellValueKey(restoreDomainData(item), numericBackend);
        if (!selection.keys.has(key) || keys.has(key)) throw new TypeError("Pivot filter values disagree with slicer selection.");
        keys.add(key);
      }
      if (keys.size !== selection.keys.size) throw new TypeError("Pivot filter values disagree with slicer selection.");
      selection.pending.delete(pivot.id);
    }
  }
  for (const selection of selected.values()) {
    budget.charge("maxCellReads", 1);
    if (selection.pending.size) throw new TypeError("Selected slicer is missing a connected Pivot filter.");
  }
}
