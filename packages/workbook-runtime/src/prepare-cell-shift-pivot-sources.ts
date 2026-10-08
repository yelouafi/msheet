import type { AuthoredPivot, PivotSource } from "./model/workbook";
import type { SheetObject } from "./model/chart";
import type { CellShift } from "./internal/cell-shift";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import { prepareCellShiftPivotSource, getCellShiftPivotSourceRanges } from "./features/cell-shift-pivot-source";
import { projectCellShiftOwner } from "./features/cell-shift-sheet-geometry";
import { validatePivotFieldRemoval } from "./features/pivot-field-removal";

/** Reserve inserted legacy-range fields and settle source retirement against
 * every surviving report/slicer. Explicit region schemas only move fields. */
export function prepareCellShiftPivotSources(input: {
  readonly sources: Readonly<Record<string, Immutable<PivotSource>>>;
  readonly pivots: Readonly<Record<string, Immutable<AuthoredPivot>>>;
  readonly objects: Readonly<Record<string, Immutable<SheetObject>>>;
}, sheetId: string, shift: CellShift, nextPivotField: number, budget: CalculationBudget) {
  if (!Number.isSafeInteger(nextPivotField) || nextPivotField < 1) throw new TypeError("Invalid Pivot field identity counter.");
  const used = new Set<string>();
  for (const source of Object.values(input.sources)) {
    if (source.kind === "table") continue;
    budget.charge("maxMaterializedCells", source.kind === "range" ? source.fieldIds.length : source.fields.length);
    for (const id of source.kind === "range" ? source.fieldIds : source.fields.map(field => field.id)) {
      budget.charge("maxCellReads", 1); used.add(id);
    }
  }
  const sources: Record<string, Immutable<PivotSource>> = Object.create(null);
  for (const [id, source] of Object.entries(input.sources)) {
    budget.charge("maxMaterializedCells", 1);
    if (source.kind === "table" || source.sheetId !== sheetId) {sources[id] = source; continue;}
    for (const range of getCellShiftPivotSourceRanges(source, budget)) projectCellShiftOwner(range, shift);
    const count = source.kind === "range" && shift.kind === "insert" && shift.axis === "col"
      && shift.affects(source.range) && shift.index > source.range.start.col && shift.index <= source.range.end.col ? shift.count : 0;
    if (!Number.isSafeInteger(nextPivotField + count)) throw new TypeError("Pivot field identity space exhausted.");
    budget.charge("maxMaterializedCells", count);
    const additions = Array.from({length: count}, () => {
      const id = `pivot-field-${nextPivotField++}`;
      if (used.has(id)) throw new TypeError("Reserved Pivot field identity already exists.");
      used.add(id); return id;
    });
    const projected = prepareCellShiftPivotSource(source, shift, additions, budget), removed = new Set(projected.removedFieldIds);
    for (const pivot of Object.values(input.pivots)) {
      budget.charge("maxCellReads", 1);
      if (pivot.sourceId !== id) continue;
      if (!projected.source) throw new TypeError("A PivotTable still uses the removed Pivot source.");
      validatePivotFieldRemoval(removed, pivot.definition, budget);
    }
    for (const object of Object.values(input.objects)) {
      budget.charge("maxCellReads", 1);
      if (object.kind === "slicer" && object.slicer.sourceId === id && (!projected.source || removed.has(object.slicer.fieldId)))
        throw new TypeError("A slicer still uses a removed Pivot source field.");
    }
    if (projected.source) sources[id] = projected.source;
  }
  return ownData({sources, nextPivotField});
}
