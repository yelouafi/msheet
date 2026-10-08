import type { PivotSource } from "../model/workbook";
import type { AxisProjection } from "../internal/axis-splice";
import { projectStructuralRange } from "../internal/structural-range";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Explicit schema: insertion moves existing fields without inventing new ones.
 * Removed data/header rows never promote a surviving record into a header. The
 * root settles removed field/source dependents and calculation owns revisions. */
export function prepareStructuralPivotRegion(source: Immutable<Extract<PivotSource, {kind: "region"}>>,
  axis: "row" | "col", splice: AxisProjection, budget: CalculationBudget) {
  budget.charge("maxMaterializedCells", source.fields.length);
  const removedFieldIds: string[] = [];
  const fields = source.fields.flatMap(field => {
    budget.charge("maxCellReads", 1);
    if (axis !== "col") return [field];
    const col = splice.mapIndex(field.sourceColumn);
    if (col === null) {removedFieldIds.push(field.id); return [];}
    return [col === field.sourceColumn ? field : ownData({...field, sourceColumn: col})];
  });
  if (!fields.length) return ownData({source: null, removedFieldIds});
  const headerRow = axis === "row" && source.headerRow !== null ? splice.mapIndex(source.headerRow) : source.headerRow;
  const dataRange = source.dataRange === null ? null : projectStructuralRange(source.dataRange, axis, splice);
  const next = {...source, fields, headerRow, dataRange};
  return ownData({source: equalData(next, source) ? source : next, removedFieldIds});
}
