import {
  isNumericValue,
  numberBackend,
  type NumericBackend,
} from "@msheet/core/numeric";
import { normalizePivotDefinition } from "../definition";
import { materializePivotDateGroupings } from "../date-grouping";
import { materializePivotManualGroupings } from "../manual-grouping";
import { materializePivotNumericGroupings } from "../numeric-grouping";
import type { PivotSourceMember } from "../source-member";
import type { ResolvedPivotSource } from "../source";
import type {
  ComputePivotResultInput,
  PivotRecord,
  PivotSourceField,
} from "../types";
import type { PreparedPivotComputationInput } from "./contracts";
import { validatePivotDefinition } from "./validate-definition";
import {reservePivotCells, type PivotAllocationBudget} from "../allocation";

export interface PreparePivotComputationInputOptions {
  sourceMembers?: readonly PivotSourceMember[];
  allocation?: PivotAllocationBudget;
}

/**
 * Validates public authoring input and creates the canonical pipeline input.
 */
export function preparePivotComputationInput(
  input: ComputePivotResultInput,
  options: PreparePivotComputationInputOptions = {},
): PreparedPivotComputationInput {
  const numericBackend = input.numericBackend ?? numberBackend;
  let fields = input.fields as ResolvedPivotSource["fields"];
  let records = input.records;
  let definition = input.definition;
  const allocation = options.allocation;
  // Grouping clones the current records and adds derived fields. Reserve a
  // conservative field-slot bound before invoking the materialization pass.
  const reserveGrouping = (addedFields: number) => reservePivotCells(allocation,
    (records.length + 1) * (fields.length + addedFields + 1));

  if ((definition.dateGroupings?.length ?? 0) > 0) {
    reserveGrouping(definition.dateGroupings!.length * 4);
    const grouped = materializePivotDateGroupings(
      { fields, records },
      definition,
      numericBackend,
      input.locale,
    );
    fields = grouped.fields;
    records = grouped.records;
    definition = grouped.definition;
  }
  if ((definition.numericGroupings?.length ?? 0) > 0) {
    reserveGrouping(definition.numericGroupings!.length);
    const grouped = materializePivotNumericGroupings(
      { fields, records },
      definition,
      numericBackend,
    );
    fields = grouped.fields;
    records = grouped.records;
    definition = grouped.definition;
  }
  if ((definition.manualGroupings?.length ?? 0) > 0) {
    reserveGrouping(definition.manualGroupings!.length);
    const grouped = materializePivotManualGroupings(
      { fields, records },
      definition,
      numericBackend,
    );
    fields = grouped.fields;
    records = grouped.records;
    definition = grouped.definition;
  }

  const hasMaterializedGroupings = (
    (input.definition.dateGroupings?.length ?? 0) > 0
    || (input.definition.numericGroupings?.length ?? 0) > 0
    || (input.definition.manualGroupings?.length ?? 0) > 0
  );
  const sourceMembers = !hasMaterializedGroupings && options.sourceMembers
    ? options.sourceMembers
    : createPivotSourceMembers(fields, records, numericBackend, allocation);
  validatePivotDefinition(fields, definition, numericBackend);
  return {
    fields,
    records,
    definition: normalizePivotDefinition(definition),
    ...(input.locale !== undefined ? { locale: input.locale } : {}),
    numericBackend,
    sourceMembers,
  };
}

function createPivotSourceMembers(
  fields: readonly PivotSourceField[],
  records: readonly PivotRecord[],
  numericBackend: NumericBackend,
  allocation?: PivotAllocationBudget,
): PivotSourceMember[] {
  const members: PivotSourceMember[] = [];
  for (const field of fields) {
    const memberByKey = new Map<string, PivotSourceMember>();
    for (const record of records) {
      const value = record[field.id] ?? null;
      const key = createPivotSourceMemberKey(value, numericBackend);
      const existing = memberByKey.get(key);
      if (existing) {
        existing.count += 1;
        continue;
      }
      reservePivotCells(allocation, 1);
      const member: PivotSourceMember = {
        fieldId: field.id,
        value,
        count: 1,
      };
      memberByKey.set(key, member);
      members.push(member);
    }
  }
  return members;
}

function createPivotSourceMemberKey(
  value: PivotRecord[string],
  numericBackend: NumericBackend,
): string {
  if (value === null || value === undefined) return "blank";
  if (isNumericValue(value)) {
    return `number:${numericBackend.toCanonicalString(value)}`;
  }
  if (typeof value === "string") return `string:${value.length}:${value}`;
  if (typeof value === "boolean") {
    return `boolean:${value ? "true" : "false"}`;
  }
  return `error:${value.type}`;
}
