import type { PivotAggregation, PivotMeasure, PivotValueCalculation } from "@msheet/core/pivot-definition";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import { decodeDocumentValue } from "../model/document-value";
import type { StoredDomain } from "../model/value";

function calculation(input: unknown): Immutable<StoredDomain<PivotValueCalculation>> {
  const value = record(input, ["kind", "baseFieldId", "baseItem"]);
  if (["normal", "percentOfGrandTotal", "percentOfRowTotal", "percentOfColumnTotal", "percentOfParentRowTotal", "percentOfParentColumnTotal"].includes(value.kind as string)) {
    record(value, ["kind"]);
    return ownData({kind: value.kind} as StoredDomain<PivotValueCalculation>);
  }
  if (typeof value.kind !== "string" || !["differenceFrom", "percentDifferenceFrom", "runningTotal", "percentRunningTotal", "rankSmallestToLargest", "rankLargestToSmallest"].includes(value.kind)
    || typeof value.baseFieldId !== "string" || !value.baseFieldId.trim()) throw new TypeError("Invalid Pivot value calculation.");
  if (value.kind === "differenceFrom" || value.kind === "percentDifferenceFrom") {
    const item = record(value.baseItem, ["kind", "value"]);
    if (item.kind === "item") return ownData({kind: value.kind, baseFieldId: value.baseFieldId, baseItem: {kind: "item", value: decodeDocumentValue(item.value)}});
    record(item, ["kind"]);
    if (item.kind !== "previous" && item.kind !== "next") throw new TypeError("Invalid Pivot base item.");
    return ownData({kind: value.kind, baseFieldId: value.baseFieldId, baseItem: {kind: item.kind}});
  }
  record(value, ["kind", "baseFieldId"]);
  return ownData({kind: value.kind, baseFieldId: value.baseFieldId} as StoredDomain<PivotValueCalculation>);
}

/** Decode authored measure identities and calculations. Whether referenced
 * source/base fields exist and belong to an axis is checked with the full definition. */
export function decodeDocumentPivotMeasures(input: unknown, budget: CalculationBudget) {
  if (!Array.isArray(input)) throw new TypeError("Expected Pivot measures.");
  budget.charge("maxMaterializedCells", input.length);
  const measures: Immutable<StoredDomain<PivotMeasure>>[] = [], ids = new Set<string>(), captions = new Set<string>();
  for (let index = 0; index < input.length; index++) {
    const field = Object.getOwnPropertyDescriptor(input, String(index));
    if (!field || !("value" in field)) throw new TypeError("Invalid Pivot measure entry.");
    const value = record(field.value, ["id", "sourceFieldId", "caption", "summarizeBy", "displayFormat", "valueCalculation"]);
    if (typeof value.id !== "string" || !value.id.trim() || ids.has(value.id) || typeof value.sourceFieldId !== "string" || !value.sourceFieldId.trim()
      || typeof value.caption !== "string" || !value.caption.trim() || captions.has(value.caption.trim().toLowerCase())
      || typeof value.summarizeBy !== "string" || !["sum", "count", "countNumbers", "average", "min", "max"].includes(value.summarizeBy)
      || value.displayFormat !== undefined && typeof value.displayFormat !== "string") throw new TypeError("Invalid Pivot measure metadata.");
    ids.add(value.id); captions.add(value.caption.trim().toLowerCase());
    measures.push(ownData({id: value.id, sourceFieldId: value.sourceFieldId, caption: value.caption, summarizeBy: value.summarizeBy as PivotAggregation,
      ...(typeof value.displayFormat === "string" ? {displayFormat: value.displayFormat} : {}),
      ...(value.valueCalculation === undefined ? {} : {valueCalculation: calculation(value.valueCalculation)})}));
  }
  return ownData(measures);
}
