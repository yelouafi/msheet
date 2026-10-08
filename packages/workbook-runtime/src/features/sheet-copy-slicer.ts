import type { PivotSlicerSheetObjectSpec } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** A copied slicer follows its copied connected reports. When their source is
 * duplicated, original reports cannot connect to that new source. A slicer with
 * no copied report retains its original source and connections. */
export function copySheetSlicer(slicer: Immutable<PivotSlicerSheetObjectSpec>, mapping: {
  readonly pivots: Readonly<Record<string, string>>;
  readonly pivotSources: Readonly<Record<string, string>>;
  readonly sourceFields: Readonly<Record<string, Readonly<Record<string, string>>>>;
}, budget: CalculationBudget): Immutable<PivotSlicerSheetObjectSpec> {
  budget.charge("maxExpressionSteps", slicer.pivotTableIds.length);
  const hasCopiedReport = slicer.pivotTableIds.some(id => Object.hasOwn(mapping.pivots, id));
  const followsSource = hasCopiedReport && Object.hasOwn(mapping.pivotSources, slicer.sourceId);
  const sourceId = followsSource ? mapping.pivotSources[slicer.sourceId]! : slicer.sourceId;
  let fieldId = slicer.fieldId;
  if (followsSource) {
    const fields = Object.hasOwn(mapping.sourceFields, slicer.sourceId) ? mapping.sourceFields[slicer.sourceId] : undefined;
    if (!fields || !Object.hasOwn(fields, fieldId) || !fields[fieldId]) throw new TypeError("Missing copied slicer source field.");
    fieldId = fields[fieldId]!;
  }
  budget.charge("maxMaterializedCells", 1 + slicer.pivotTableIds.length);
  const pivotTableIds: string[] = [], seen = new Set<string>();
  for (const id of slicer.pivotTableIds) {
    budget.charge("maxExpressionSteps", 1 + id.length);
    const copied = Object.hasOwn(mapping.pivots, id);
    if (followsSource && !copied) continue;
    const target = copied ? mapping.pivots[id]! : id;
    if (!target || seen.has(target)) throw new TypeError("Invalid copied slicer report connection.");
    seen.add(target); pivotTableIds.push(target);
  }
  if (!pivotTableIds.length || !sourceId || !fieldId) throw new TypeError("Copied slicer requires a source and report connection.");
  return ownData({...slicer, sourceId, fieldId, pivotTableIds});
}
