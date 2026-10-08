import { normalizeBounds } from "@msheet/core/bounds";
import type { PivotSource } from "../model/workbook";
import type { AxisProjection } from "../internal/axis-splice";
import { projectStructuralRange } from "../internal/structural-range";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Legacy rectangular schema follows its physical columns. New field IDs must
 * be reserved by the root; deleting the header requires explicit region/schema
 * conversion, never silently interpreting the next record as field names. */
export function prepareStructuralPivotRange(source: Immutable<Extract<PivotSource, {kind: "range"}>>,
  axis: "row" | "col", splice: AxisProjection, additions: readonly string[], budget: CalculationBudget) {
  const bounds = normalizeBounds(source.range), width = bounds.bottomRight.col - bounds.topLeft.col + 1;
  if (source.fieldIds.length !== width) throw new TypeError("Pivot range fields must match source columns.");
  const count = axis === "col" && splice.kind === "insert" && splice.index > bounds.topLeft.col
    && splice.index <= bounds.bottomRight.col && splice.index < splice.size - splice.count ? splice.count : 0;
  if (additions.length !== count) throw new TypeError("Inserted Pivot source columns require reserved field identities.");
  budget.charge("maxMaterializedCells", source.fieldIds.length + additions.length);
  const used = new Set(source.fieldIds);
  for (const id of additions) {
    budget.charge("maxCellReads", 1);
    if (typeof id !== "string" || !id || used.has(id)) throw new TypeError("Pivot field identities must be distinct.");
    used.add(id);
  }
  const range = projectStructuralRange(source.range, axis, splice);
  if (!range) return ownData({source: null, removedFieldIds: source.fieldIds});
  if (axis === "row" && splice.mapIndex(bounds.topLeft.row) === null)
    throw new TypeError("Deleting a Pivot range header requires explicit schema conversion.");
  const removedFieldIds: string[] = [], fieldIds: string[] = [];
  source.fieldIds.forEach((id, offset) => {
    budget.charge("maxCellReads", 1);
    const col = bounds.topLeft.col + offset;
    if (count && col === splice.index) for (const addition of additions) fieldIds.push(addition);
    if (axis === "col" && splice.mapIndex(col) === null) removedFieldIds.push(id); else fieldIds.push(id);
  });
  const next = {...source, range, fieldIds};
  return ownData({source: equalData(next, source) ? source : next, removedFieldIds});
}
