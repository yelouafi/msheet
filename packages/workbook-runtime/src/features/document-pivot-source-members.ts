import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import { createPivotCellValueKey, type PivotSourceMember } from "@msheet/pivot";
import { ownData, type Immutable } from "../internal/owned-data";
import { restoreDomainData } from "../model/domain-data";
import type { StoredDomain } from "../model/value";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord } from "../model/document-record";
import { decodeDocumentValue } from "../model/document-value";

/** Member counts cover the original records for every effective field, before
 * report/axis filtering. Value-to-record correspondence is verified later. */
export function decodeDocumentPivotSourceMembers(input: unknown, fieldIds: readonly string[], capturedRecordCount: number, budget: CalculationBudget, numericBackend: NumericBackend = numberBackend) {
  if (!Array.isArray(input) || !Number.isSafeInteger(capturedRecordCount) || capturedRecordCount < 0) throw new TypeError("Invalid Pivot source-member collection.");
  budget.charge("maxMaterializedCells", input.length + fieldIds.length);
  const fields = new Map(fieldIds.map(id => [id, {count: 0, keys: new Set<string>()}]));
  if (fields.size !== fieldIds.length) throw new TypeError("Duplicate Pivot source-member field.");
  const members: Immutable<StoredDomain<PivotSourceMember>>[] = [];
  for (let index = 0; index < input.length; index++) {
    const item = Object.getOwnPropertyDescriptor(input, String(index));
    if (!item || !("value" in item)) throw new TypeError("Invalid Pivot source-member entry.");
    const value = readDocumentRecord(item.value, ["fieldId", "value", "count"]);
    const field = typeof value.fieldId === "string" ? fields.get(value.fieldId) : undefined;
    if (!field || typeof value.count !== "number" || !Number.isSafeInteger(value.count) || value.count < 1
      || value.count > capturedRecordCount - field.count) throw new TypeError("Invalid Pivot source-member field or count.");
    const decoded = decodeDocumentValue(value.value);
    budget.charge("maxDependencyEdges", 1);
    const key = createPivotCellValueKey(restoreDomainData(decoded), numericBackend);
    if (field.keys.has(key)) throw new TypeError("Duplicate Pivot source member.");
    field.keys.add(key); field.count += value.count;
    members.push(ownData({fieldId: value.fieldId as string, value: decoded, count: value.count}));
  }
  if ([...fields.values()].some(field => field.count !== capturedRecordCount)) throw new TypeError("Pivot source members do not cover every captured field.");
  return ownData(members);
}
