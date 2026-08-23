import { isNumericValue, type NumericBackend, type NumericValue } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import type { PivotComputationOutput } from "./computation-job";
import { clonePivotMeasure, normalizePivotDefinition } from "./definition";
import type { PivotSourceMember } from "./report";
import type {
  NormalizedPivotDefinition,
  PivotMeasure,
  PivotMemberNode,
  PivotMemberReference,
  PivotResult,
  PivotResultCell,
  PivotResultValueRole,
  PivotSourceField,
  PivotSourceFieldKind,
} from "./types";
import { PivotComputationError } from "./types";
import { validatePivotDefinition } from "./pipeline/validate-definition";
import { cloneValidatedCellValue } from "./value";

const FIELD_KINDS = new Set<PivotSourceFieldKind>([
  "blank",
  "boolean",
  "date",
  "date-time",
  "mixed",
  "number",
  "text",
  "time",
]);

const RESULT_ROLES = new Set<PivotResultValueRole>([
  "value",
  "rowSubtotal",
  "columnSubtotal",
  "subtotal",
  "rowGrandTotal",
  "columnGrandTotal",
  "grandTotal",
]);

function invalidOutput(message: string): never {
  throw new PivotComputationError(
    "invalidDefinition",
    `Pivot computation executor returned invalid output: ${message}`,
  );
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function requireString(value: unknown, label: string): string {
  if (typeof value !== "string" || value.length === 0) invalidOutput(`${label} must be a non-empty string.`);
  return value;
}

function requireCount(value: unknown, label: string): number {
  if (!Number.isSafeInteger(value) || (value as number) < 0) {
    invalidOutput(`${label} must be a non-negative safe integer.`);
  }
  return value as number;
}

function cloneNumericValue(value: unknown, label: string): NumericValue {
  const owned = cloneValidatedCellValue(value);
  if (!isNumericValue(owned)) invalidOutput(`${label} must be numeric.`);
  return owned;
}

export function cloneValidatedPivotSourceField(
  value: unknown,
): PivotSourceField {
  if (!isRecord(value)) invalidOutput("source fields must be objects.");
  const id = requireString(value.id, "source field id");
  const name = requireString(value.name, `source field "${id}" name`);
  const kind = value.kind;
  if (kind !== undefined && !FIELD_KINDS.has(kind as PivotSourceFieldKind)) {
    invalidOutput(`source field "${id}" has an unsupported kind.`);
  }
  if (value.displayFormat !== undefined && typeof value.displayFormat !== "string") {
    invalidOutput(`source field "${id}" has an invalid display format.`);
  }
  let dateGrouping: PivotSourceField["dateGrouping"];
  if (value.dateGrouping !== undefined) {
    if (!isRecord(value.dateGrouping)) invalidOutput(`source field "${id}" has invalid date grouping.`);
    const level = value.dateGrouping.level;
    if (level !== "year" && level !== "quarter" && level !== "month" && level !== "day") {
      invalidOutput(`source field "${id}" has invalid date grouping.`);
    }
    const memberLabels = value.dateGrouping.memberLabels;
    if (
      memberLabels !== undefined
      && (!Array.isArray(memberLabels) || memberLabels.some((label) => typeof label !== "string"))
    ) {
      invalidOutput(`source field "${id}" has invalid date-group member labels.`);
    }
    dateGrouping = {
      sourceFieldId: requireString(value.dateGrouping.sourceFieldId, "date-group source field id"),
      level,
      ...(memberLabels ? { memberLabels: [...memberLabels] as string[] } : {}),
    };
  }
  let numericGrouping: PivotSourceField["numericGrouping"];
  if (value.numericGrouping !== undefined) {
    if (!isRecord(value.numericGrouping)) invalidOutput(`source field "${id}" has invalid numeric grouping.`);
    numericGrouping = {
      sourceFieldId: requireString(value.numericGrouping.sourceFieldId, "numeric-group source field id"),
      start: cloneNumericValue(value.numericGrouping.start, "numeric-group start"),
      end: cloneNumericValue(value.numericGrouping.end, "numeric-group end"),
      step: cloneNumericValue(value.numericGrouping.step, "numeric-group step"),
    };
  }
  let manualGrouping: PivotSourceField["manualGrouping"];
  if (value.manualGrouping !== undefined) {
    if (!isRecord(value.manualGrouping) || !Array.isArray(value.manualGrouping.groups)) {
      invalidOutput(`source field "${id}" has invalid manual grouping.`);
    }
    manualGrouping = {
      sourceFieldId: requireString(value.manualGrouping.sourceFieldId, "manual-group source field id"),
      groups: value.manualGrouping.groups.map((group) => {
        if (!isRecord(group)) invalidOutput(`source field "${id}" has an invalid manual group.`);
        return {
          id: requireString(group.id, "manual-group id"),
          name: requireString(group.name, "manual-group name"),
        };
      }),
    };
  }
  return {
    id,
    name,
    ...(kind !== undefined ? { kind: kind as PivotSourceFieldKind } : {}),
    ...(value.displayFormat !== undefined ? { displayFormat: value.displayFormat } : {}),
    ...(dateGrouping ? { dateGrouping } : {}),
    ...(numericGrouping ? { numericGrouping } : {}),
    ...(manualGrouping ? { manualGrouping } : {}),
  };
}

function validateDefinitionCellValues(definition: unknown): void {
  if (!isRecord(definition)) invalidOutput("definition must be an object.");
  if (Array.isArray(definition.filters)) {
    for (const filter of definition.filters) {
      if (!isRecord(filter)) invalidOutput("definition filters must be objects.");
      if (filter.kind === "items" || filter.kind === "axisItems" || filter.kind === "slicerItems") {
        if (!Array.isArray(filter.items)) invalidOutput("item-filter values must be an array.");
        filter.items.forEach(cloneValidatedCellValue);
      }
      if (filter.kind === "value") {
        cloneNumericValue(filter.value, "value-filter operand");
        if (filter.secondValue !== undefined) cloneNumericValue(filter.secondValue, "value-filter second operand");
      }
    }
  }
  if (Array.isArray(definition.manualGroupings)) {
    for (const grouping of definition.manualGroupings) {
      if (!isRecord(grouping) || !Array.isArray(grouping.groups)) {
        invalidOutput("manual groupings must contain groups.");
      }
      for (const group of grouping.groups) {
        if (!isRecord(group) || !Array.isArray(group.items)) invalidOutput("manual groups must contain items.");
        group.items.forEach(cloneValidatedCellValue);
      }
    }
  }
  if (Array.isArray(definition.measures)) {
    for (const measure of definition.measures) {
      if (!isRecord(measure) || !isRecord(measure.valueCalculation)) continue;
      const baseItem = measure.valueCalculation.baseItem;
      if (isRecord(baseItem) && baseItem.kind === "item") cloneValidatedCellValue(baseItem.value);
    }
  }
}

function cloneDefinition(
  value: unknown,
  fields: readonly PivotSourceField[],
  numericBackend: NumericBackend,
): NormalizedPivotDefinition {
  validateDefinitionCellValues(value);
  let normalized: NormalizedPivotDefinition;
  try {
    validatePivotDefinition(fields, value as NormalizedPivotDefinition, numericBackend);
    normalized = normalizePivotDefinition(value as NormalizedPivotDefinition);
  } catch (error) {
    if (error instanceof PivotComputationError) throw error;
    invalidOutput("definition is malformed.");
  }
  return normalized!;
}

function cloneMemberReference(
  value: unknown,
  fieldIds: ReadonlySet<string>,
): PivotMemberReference {
  if (!isRecord(value)) invalidOutput("member references must be objects.");
  const fieldId = requireString(value.fieldId, "member field id");
  if (!fieldIds.has(fieldId)) invalidOutput(`member references unknown field "${fieldId}".`);
  return {
    fieldId,
    memberId: requireString(value.memberId, "member id"),
    memberKey: requireString(value.memberKey, "member key"),
    value: cloneValidatedCellValue(value.value),
    displayValue: cloneValidatedCellValue(value.displayValue),
  };
}

function cloneMemberNode(
  value: unknown,
  fieldIds: ReadonlySet<string>,
  ancestors: WeakSet<object>,
): PivotMemberNode {
  if (!isRecord(value) || !Array.isArray(value.children)) invalidOutput("member nodes must contain children.");
  if (ancestors.has(value)) invalidOutput("member trees cannot contain cycles.");
  ancestors.add(value);
  const fieldId = requireString(value.fieldId, "member-node field id");
  if (!fieldIds.has(fieldId)) invalidOutput(`member node references unknown field "${fieldId}".`);
  const result: PivotMemberNode = {
    id: requireString(value.id, "member-node id"),
    fieldId,
    memberKey: requireString(value.memberKey, "member-node key"),
    value: cloneValidatedCellValue(value.value),
    displayValue: cloneValidatedCellValue(value.displayValue),
    recordCount: requireCount(value.recordCount, "member-node record count"),
    children: value.children.map((child) => cloneMemberNode(child, fieldIds, ancestors)),
  };
  ancestors.delete(value);
  return result;
}

function cloneResultCell(
  value: unknown,
  fieldIds: ReadonlySet<string>,
  measureIds: ReadonlySet<string>,
): PivotResultCell {
  if (!isRecord(value) || !isRecord(value.coordinates)) invalidOutput("result cells must contain coordinates.");
  if (!RESULT_ROLES.has(value.role as PivotResultValueRole)) invalidOutput("result cell has an invalid role.");
  const coordinates = value.coordinates;
  if (!Array.isArray(coordinates.row) || !Array.isArray(coordinates.column)) {
    invalidOutput("result cell coordinates must contain row and column arrays.");
  }
  const measureId = requireString(coordinates.measureId, "result-cell measure id");
  if (!measureIds.has(measureId)) invalidOutput(`result cell references unknown measure "${measureId}".`);
  return {
    value: cloneValidatedCellValue(value.value),
    role: value.role as PivotResultValueRole,
    coordinates: {
      row: coordinates.row.map((member) => cloneMemberReference(member, fieldIds)),
      column: coordinates.column.map((member) => cloneMemberReference(member, fieldIds)),
      measureId,
    },
    sourceRecordCount: requireCount(value.sourceRecordCount, "result-cell source record count"),
    nonBlankValueCount: requireCount(value.nonBlankValueCount, "result-cell non-blank count"),
    numericValueCount: requireCount(value.numericValueCount, "result-cell numeric count"),
  };
}

function cloneResult(
  value: unknown,
  fields: readonly PivotSourceField[],
  definition: NormalizedPivotDefinition,
  numericBackend: NumericBackend,
): PivotResult {
  if (
    !isRecord(value)
    || !Array.isArray(value.rowTree)
    || !Array.isArray(value.columnTree)
    || !Array.isArray(value.measures)
    || !Array.isArray(value.cells)
    || !Array.isArray(value.groupCells)
  ) invalidOutput("result must contain all result collections.");
  validateDefinitionCellValues({ measures: value.measures });
  try {
    validatePivotDefinition(fields, {
      ...definition,
      measures: value.measures as PivotMeasure[],
    }, numericBackend);
  } catch (error) {
    if (error instanceof PivotComputationError) throw error;
    invalidOutput("result measures are malformed.");
  }
  const measures = value.measures.map((measure) => clonePivotMeasure(measure as PivotMeasure));
  const fieldIds = new Set(fields.map((field) => field.id));
  const measureIds = new Set(measures.map((measure) => measure.id));
  const sourceRecordCount = requireCount(value.sourceRecordCount, "source record count");
  const includedRecordCount = requireCount(value.includedRecordCount, "included record count");
  if (includedRecordCount > sourceRecordCount) invalidOutput("included record count exceeds source count.");
  return {
    rowTree: value.rowTree.map((node) => cloneMemberNode(node, fieldIds, new WeakSet())),
    columnTree: value.columnTree.map((node) => cloneMemberNode(node, fieldIds, new WeakSet())),
    measures,
    cells: value.cells.map((cell) => cloneResultCell(cell, fieldIds, measureIds)),
    groupCells: value.groupCells.map((cell) => cloneResultCell(cell, fieldIds, measureIds)),
    sourceRecordCount,
    includedRecordCount,
  };
}

function cloneSourceMembers(
  value: unknown,
  fieldIds: ReadonlySet<string>,
): readonly PivotSourceMember[] {
  if (!Array.isArray(value)) invalidOutput("source members must be an array.");
  return value.map((member): PivotSourceMember => {
    if (!isRecord(member)) invalidOutput("source members must be objects.");
    const fieldId = requireString(member.fieldId, "source-member field id");
    if (!fieldIds.has(fieldId)) invalidOutput(`source member references unknown field "${fieldId}".`);
    const count = requireCount(member.count, "source-member count");
    if (count === 0) invalidOutput("source-member count must be positive.");
    return {
      fieldId,
      value: cloneValidatedCellValue(member.value),
      count,
    };
  });
}

/** Validates host executor output and returns a graph wholly owned by workbook. */
export function cloneValidatedPivotComputationOutput(
  value: unknown,
  numericBackend: NumericBackend,
): PivotComputationOutput {
  if (!isRecord(value) || !Array.isArray(value.fields)) {
    invalidOutput("output must be an object with fields.");
  }
  const fields = value.fields.map(cloneValidatedPivotSourceField);
  const definition = cloneDefinition(value.definition, fields, numericBackend);
  const fieldIds = new Set(fields.map((field) => field.id));
  return {
    fields,
    definition,
    result: cloneResult(value.result, fields, definition, numericBackend),
    sourceMembers: cloneSourceMembers(value.sourceMembers, fieldIds),
  };
}

export function cloneValidatedPivotRecords(
  records: readonly Record<string, CellValue | undefined>[],
): readonly Record<string, CellValue | undefined>[] {
  return records.map((record) => Object.fromEntries(
    Object.entries(record).map(([fieldId, value]) => [
      fieldId,
      value === undefined ? undefined : cloneValidatedCellValue(value),
    ]),
  ));
}
