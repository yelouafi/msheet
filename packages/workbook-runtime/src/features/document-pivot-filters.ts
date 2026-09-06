import type { PivotFilter, PivotLabelFilterOperator, PivotValueFilterOperator } from "@msheet/core/pivot-definition";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import { decodeDocumentValue } from "../model/document-value";
import type { StoredDomain } from "../model/value";

/** Filter kind retains ownership: report, axis and slicer selections must not
 * become interchangeable during loading. Field/measure/slicer references are
 * validated after the full definition and object catalogs are available. */
export function decodeDocumentPivotFilters(input: unknown, budget: CalculationBudget) {
  const list = (input: unknown) => {
    if (!Array.isArray(input)) throw new TypeError("Expected Pivot filter list.");
    budget.charge("maxMaterializedCells", input.length);
    const result: unknown[] = [];
    for (let index = 0; index < input.length; index++) {
      const field = Object.getOwnPropertyDescriptor(input, String(index));
      if (!field || !("value" in field)) throw new TypeError("Invalid Pivot filter list entry.");
      result.push(field.value);
    }
    return result;
  };
  const numeric = (input: unknown) => {
    const value = decodeDocumentValue(input);
    if (!value || typeof value !== "object" || value.kind !== "number") throw new TypeError("Expected a stored numeric filter threshold.");
    return value;
  };
  const ids = new Set<string>();
  const filters: Immutable<StoredDomain<PivotFilter>>[] = [];
  for (const item of list(input)) {
    const value = record(item, ["id", "kind", "fieldId", "mode", "items", "slicerId", "operator", "value", "secondValue", "measureId", "direction", "count"]);
    if (typeof value.id !== "string" || !value.id.trim() || ids.has(value.id) || typeof value.fieldId !== "string" || !value.fieldId.trim()) throw new TypeError("Invalid Pivot filter identity.");
    ids.add(value.id);
    const common = {id: value.id, fieldId: value.fieldId};
    if (value.kind === "items" || value.kind === "axisItems" || value.kind === "slicerItems") {
      record(value, value.kind === "slicerItems" ? ["id", "kind", "fieldId", "mode", "items", "slicerId"] : ["id", "kind", "fieldId", "mode", "items"]);
      if (value.mode !== "include" && value.mode !== "exclude") throw new TypeError("Invalid Pivot selection mode.");
      const items = list(value.items).map(decodeDocumentValue);
      if (value.kind === "slicerItems") {
        if (typeof value.slicerId !== "string" || !value.slicerId.trim()) throw new TypeError("Missing Pivot slicer owner.");
        filters.push(ownData({...common, kind: value.kind, mode: value.mode, items, slicerId: value.slicerId}));
      } else filters.push(ownData({...common, kind: value.kind, mode: value.mode, items}));
    } else if (value.kind === "label") {
      record(value, ["id", "kind", "fieldId", "operator", "value"]);
      if (typeof value.operator !== "string" || !["equals", "notEquals", "beginsWith", "endsWith", "contains", "doesNotContain"].includes(value.operator)
        || typeof value.value !== "string") throw new TypeError("Invalid Pivot label filter.");
      filters.push(ownData({...common, kind: "label", operator: value.operator as PivotLabelFilterOperator, value: value.value}));
    } else if (value.kind === "value" || value.kind === "rank") {
      if (typeof value.measureId !== "string" || !value.measureId.trim()) throw new TypeError("Missing Pivot filter measure.");
      if (value.kind === "rank") {
        record(value, ["id", "kind", "fieldId", "measureId", "direction", "count"]);
        if (value.direction !== "top" && value.direction !== "bottom" || typeof value.count !== "number" || !Number.isSafeInteger(value.count) || value.count < 1) throw new TypeError("Invalid Pivot rank filter.");
        filters.push(ownData({...common, kind: "rank", measureId: value.measureId, direction: value.direction, count: value.count}));
      } else {
        record(value, ["id", "kind", "fieldId", "measureId", "operator", "value", "secondValue"]);
        if (typeof value.operator !== "string" || !["equals", "notEquals", "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual", "between", "notBetween"].includes(value.operator)) throw new TypeError("Invalid Pivot value filter operator.");
        const between = value.operator === "between" || value.operator === "notBetween";
        if (between !== (value.secondValue !== undefined)) throw new TypeError("Invalid Pivot second filter threshold.");
        filters.push(ownData({...common, kind: "value", measureId: value.measureId, operator: value.operator as PivotValueFilterOperator, value: numeric(value.value),
          ...(between ? {secondValue: numeric(value.secondValue)} : {})}));
      }
    } else throw new TypeError("Invalid Pivot filter kind.");
  }
  return ownData(filters);
}
