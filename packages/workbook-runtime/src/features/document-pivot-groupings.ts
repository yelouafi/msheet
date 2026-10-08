import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { createPivotCellValueKey, isSupportedPivotDateGroupingLevels } from "@msheet/pivot";
import { ownData } from "../internal/owned-data";
import { restoreDomainData } from "../model/domain-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import { decodeDocumentValue } from "../model/document-value";

/** Group declarations are owned data. Source-member existence, field types and
 * derived axis relationships require the retained source during reconstruction. */
export function decodeDocumentPivotGroupings(dateInput: unknown, numericInput: unknown, manualInput: unknown, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend) {
  const list = (input: unknown) => {
    if (!Array.isArray(input)) throw new TypeError("Expected Pivot grouping list.");
    budget.charge("maxMaterializedCells", input.length);
    const result: unknown[] = [];
    for (let index = 0; index < input.length; index++) {
      const field = Object.getOwnPropertyDescriptor(input, String(index));
      if (!field || !("value" in field)) throw new TypeError("Invalid Pivot grouping entry.");
      result.push(field.value);
    }
    return result;
  };
  const usedFields = new Set<string>();
  const fieldId = (input: unknown) => {
    if (typeof input !== "string" || !input.trim() || usedFields.has(input)) throw new TypeError("Invalid or multiply grouped Pivot field.");
    usedFields.add(input); return input;
  };
  const numeric = (input: unknown) => {
    const value = decodeDocumentValue(input);
    if (!value || typeof value !== "object" || value.kind !== "number") throw new TypeError("Expected numeric Pivot grouping value.");
    return value;
  };
  const dateGroupings = list(dateInput).map(input => {
    const value = record(input, ["fieldId", "levels"]), id = fieldId(value.fieldId), levels = list(value.levels);
    if (!isSupportedPivotDateGroupingLevels(levels)) throw new TypeError("Unsupported Pivot date hierarchy.");
    return {fieldId: id, levels};
  });
  const numericGroupings = list(numericInput).map(input => {
    const value = record(input, ["fieldId", "start", "end", "step"]), id = fieldId(value.fieldId);
    const start = numeric(value.start), end = numeric(value.end), step = numeric(value.step);
    if (start.value >= end.value || step.value <= 0) throw new TypeError("Invalid numeric Pivot grouping interval.");
    return {fieldId: id, start, end, step};
  });
  const manualGroupings = list(manualInput).map(input => {
    const value = record(input, ["fieldId", "fieldName", "groups"]), id = fieldId(value.fieldId);
    if (typeof value.fieldName !== "string" || !value.fieldName.trim() || value.fieldName.trim().length > 255) throw new TypeError("Invalid manual Pivot grouping field name.");
    const ids = new Set<string>(), names = new Set<string>(), members = new Set<string>();
    const groups = list(value.groups).map(input => {
      const value = record(input, ["id", "name", "items"]);
      if (typeof value.id !== "string" || !value.id.trim() || ids.has(value.id) || typeof value.name !== "string" || !value.name.trim()
        || value.name.trim().length > 255 || names.has(value.name.trim())) throw new TypeError("Invalid manual Pivot group identity.");
      ids.add(value.id); names.add(value.name.trim());
      const items = list(value.items).map(input => {
        const item = decodeDocumentValue(input);
        budget.charge("maxDependencyEdges", 1);
        const key = createPivotCellValueKey(restoreDomainData(item), numericBackend);
        if (members.has(key)) throw new TypeError("Pivot item belongs to multiple manual groups.");
        members.add(key); return item;
      });
      if (items.length < 2) throw new TypeError("Manual Pivot groups require at least two items.");
      return {id: value.id, name: value.name, items};
    });
    if (!groups.length) throw new TypeError("Manual Pivot grouping requires groups.");
    return {fieldId: id, fieldName: value.fieldName, groups};
  });
  return ownData({dateGroupings, numericGroupings, manualGroupings});
}
