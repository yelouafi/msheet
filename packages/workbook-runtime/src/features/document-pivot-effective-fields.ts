import type { PivotSourceField, PivotSourceFieldKind, PivotDateGroupingLevel } from "@msheet/pivot";
import { ownData, type Immutable } from "../internal/owned-data";
import type { StoredDomain } from "../model/value";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import { decodeDocumentValue } from "../model/document-value";

type Field = StoredDomain<PivotSourceField> & {sourceColumn?: number};
/** Effective grouped fields may share source columns and presentation names.
 * Their IDs remain unique. Relationship to the original schema is checked later. */
export function decodeDocumentPivotEffectiveFields(input: unknown, budget: CalculationBudget) {
  const list = (input: unknown) => {
    if (!Array.isArray(input)) throw new TypeError("Expected effective Pivot field list.");
    budget.charge("maxMaterializedCells", input.length);
    const result: unknown[] = [];
    for (let index = 0; index < input.length; index++) {
      const field = Object.getOwnPropertyDescriptor(input, String(index));
      if (!field || !("value" in field)) throw new TypeError("Invalid effective Pivot list entry.");
      result.push(field.value);
    }
    return result;
  };
  const text = (input: unknown) => {
    if (typeof input !== "string" || !input.trim()) throw new TypeError("Invalid effective Pivot field text.");
    return input;
  };
  const numeric = (input: unknown) => {
    const value = decodeDocumentValue(input);
    if (!value || typeof value !== "object" || value.kind !== "number") throw new TypeError("Invalid effective numeric grouping value.");
    return value;
  };
  const ids = new Set<string>();
  const fields: Immutable<Field>[] = list(input).map(input => {
    const value = record(input, ["id", "name", "kind", "displayFormat", "sourceColumn", "dateGrouping", "numericGrouping", "manualGrouping"]);
    const id = text(value.id), name = text(value.name);
    if (ids.has(id)) throw new TypeError("Duplicate effective Pivot field identity.");
    ids.add(id);
    if (value.kind !== undefined && (typeof value.kind !== "string" || !["blank", "boolean", "date", "date-time", "mixed", "number", "text", "time"].includes(value.kind))
      || value.displayFormat !== undefined && typeof value.displayFormat !== "string"
      || value.sourceColumn !== undefined && (typeof value.sourceColumn !== "number" || !Number.isSafeInteger(value.sourceColumn) || value.sourceColumn < 0 || value.sourceColumn >= Number.MAX_SAFE_INTEGER)) throw new TypeError("Invalid effective Pivot field metadata.");
    if ([value.dateGrouping, value.numericGrouping, value.manualGrouping].filter(value => value !== undefined).length > 1) throw new TypeError("Competing effective Pivot grouping metadata.");
    const field: Field = {id, name, ...(typeof value.kind === "string" ? {kind: value.kind as PivotSourceFieldKind} : {}),
      ...(typeof value.displayFormat === "string" ? {displayFormat: value.displayFormat} : {}), ...(typeof value.sourceColumn === "number" ? {sourceColumn: value.sourceColumn} : {})};
    if (value.dateGrouping !== undefined) {
      const valueGroup = record(value.dateGrouping, ["sourceFieldId", "level", "memberLabels"]);
      if (typeof valueGroup.level !== "string" || !["year", "quarter", "month", "day"].includes(valueGroup.level)) throw new TypeError("Invalid effective date grouping level.");
      let memberLabels: string[] | undefined;
      if (valueGroup.memberLabels !== undefined) {
        memberLabels = list(valueGroup.memberLabels).map(text);
        if (valueGroup.level !== "month" || memberLabels.length !== 12) throw new TypeError("Invalid effective month labels.");
      }
      field.dateGrouping = {sourceFieldId: text(valueGroup.sourceFieldId), level: valueGroup.level as PivotDateGroupingLevel,
        ...(memberLabels === undefined ? {} : {memberLabels})};
    }
    if (value.numericGrouping !== undefined) {
      const valueGroup = record(value.numericGrouping, ["sourceFieldId", "start", "end", "step"]);
      const start = numeric(valueGroup.start), end = numeric(valueGroup.end), step = numeric(valueGroup.step);
      if (start.value >= end.value || step.value <= 0) throw new TypeError("Invalid effective numeric interval.");
      field.numericGrouping = {sourceFieldId: text(valueGroup.sourceFieldId), start, end, step};
    }
    if (value.manualGrouping !== undefined) {
      const valueGroup = record(value.manualGrouping, ["sourceFieldId", "groups"]), groupIds = new Set<string>(), names = new Set<string>();
      const groups = list(valueGroup.groups).map(input => {
        const group = record(input, ["id", "name"]), id = text(group.id), name = text(group.name);
        if (groupIds.has(id) || names.has(name.trim()) || name.trim().length > 255) throw new TypeError("Invalid effective manual group identity.");
        groupIds.add(id); names.add(name.trim()); return {id, name};
      });
      if (!groups.length) throw new TypeError("Empty effective manual grouping.");
      field.manualGrouping = {sourceFieldId: text(valueGroup.sourceFieldId), groups};
    }
    return ownData(field);
  });
  return ownData(fields);
}
