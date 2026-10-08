import type { PivotSlicerSheetObjectSpec } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { readDocumentRecord } from "../model/document-record";
import type { CalculationBudget } from "../model/calculation-limits";

/** Decode durable selection and connection metadata. Retired selected members
 * may remain in the document; deriving active filters is a separate owner check. */
export function decodeDocumentSlicer(input: unknown,
  sources: Readonly<Record<string, {readonly fieldIds: readonly string[]}>>,
  pivots: Readonly<Record<string, {readonly sourceId: string}>>, budget: CalculationBudget) {
  const value = readDocumentRecord(input, ["sourceId", "fieldId", "pivotTableIds", "presentation", "selectedMemberKeys", "timelineLevel"]);
  if (typeof value.sourceId !== "string" || !Object.hasOwn(sources, value.sourceId) || typeof value.fieldId !== "string") throw new TypeError("Missing slicer source or field.");
  const fields = sources[value.sourceId].fieldIds;
  budget.charge("maxCellReads", fields.length);
  if (!fields.includes(value.fieldId)) throw new TypeError("Missing slicer field.");
  function list(input: unknown) {
    if (!Array.isArray(input)) throw new TypeError("Invalid slicer identity list.");
    budget.charge("maxMaterializedCells", input.length);
    const result: string[] = [], seen = new Set<string>();
    for (let index = 0; index < input.length; index++) {
      const item = Object.getOwnPropertyDescriptor(input, String(index));
      if (!item || !("value" in item) || typeof item.value !== "string" || !item.value.length || seen.has(item.value)) throw new TypeError("Invalid or duplicate slicer identity.");
      seen.add(item.value); result.push(item.value);
    }
    return result;
  }
  const pivotTableIds = list(value.pivotTableIds);
  if (!pivotTableIds.length) throw new TypeError("Slicer requires a Pivot connection.");
  for (const id of pivotTableIds) {
    budget.charge("maxDependencyEdges", 1);
    if (!Object.hasOwn(pivots, id) || pivots[id].sourceId !== value.sourceId) throw new TypeError("Incompatible slicer Pivot connection.");
  }
  if (value.presentation !== undefined && value.presentation !== "list" && value.presentation !== "timeline") throw new TypeError("Invalid slicer presentation.");
  if (value.timelineLevel !== undefined && (value.presentation !== "timeline" || !["year", "quarter", "month", "day"].includes(value.timelineLevel as string))) throw new TypeError("Invalid slicer timeline level.");
  return ownData({sourceId: value.sourceId, fieldId: value.fieldId, pivotTableIds,
    ...(value.presentation === undefined ? {} : {presentation: value.presentation}),
    ...(value.timelineLevel === undefined ? {} : {timelineLevel: value.timelineLevel as NonNullable<PivotSlicerSheetObjectSpec["timelineLevel"]>}),
    ...(value.selectedMemberKeys === undefined ? {} : {selectedMemberKeys: list(value.selectedMemberKeys)})} satisfies PivotSlicerSheetObjectSpec);
}
