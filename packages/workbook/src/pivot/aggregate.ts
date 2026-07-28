import {
  isNumericValue,
  numberBackend,
  type NumericBackend,
  type NumericValue,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import {
  PivotComputationError,
  type PivotAggregation,
  type ComputePivotResultInput,
  type PivotDefinition,
  type PivotFieldId,
  type PivotFilter,
  type PivotItemFilterMode,
  type PivotMeasure,
  type PivotMemberId,
  type PivotMemberNode,
  type PivotMemberReference,
  type PivotRecord,
  type PivotResult,
  type PivotResultCell,
  type PivotResultValueRole,
  type PivotSourceField,
} from "./types";

interface MutablePivotMemberNode {
  id: PivotMemberId;
  fieldId: PivotFieldId;
  value: CellValue;
  recordCount: number;
  children: MutablePivotMemberNode[];
  childByItemKey: Map<string, MutablePivotMemberNode>;
}

interface PivotAxisTreeBuilder {
  roots: MutablePivotMemberNode[];
  rootByItemKey: Map<string, MutablePivotMemberNode>;
}

interface PivotAccumulator {
  sum: NumericValue | null;
  min: NumericValue | null;
  max: NumericValue | null;
  sourceRecordCount: number;
  nonBlankValueCount: number;
  numericValueCount: number;
}

interface PivotMemberIdentityPart {
  fieldId: PivotFieldId;
  itemKey: string;
}

interface CompiledPivotItemFilter {
  fieldId: PivotFieldId;
  mode: PivotItemFilterMode;
  itemKeys: ReadonlySet<string>;
}

const EMPTY_MEMBER_PATH: readonly PivotMemberReference[] = [];
const SUPPORTED_AGGREGATIONS: ReadonlySet<PivotAggregation> = new Set([
  "sum",
  "count",
  "countNumbers",
  "average",
  "min",
  "max",
]);

export function computePivotResult(input: ComputePivotResultInput): PivotResult {
  validateDefinition(input.fields, input.definition);

  const numericBackend = input.numericBackend ?? numberBackend;
  const filters = compilePivotFilters(input.definition.filters, numericBackend);
  const rowTreeBuilder = createAxisTreeBuilder();
  const columnTreeBuilder = createAxisTreeBuilder();
  const rowLeafPaths = new Map<string, readonly PivotMemberReference[]>();
  const columnLeafPaths = new Map<string, readonly PivotMemberReference[]>();
  const accumulators = new Map<string, PivotAccumulator>();
  const hasRowFields = input.definition.rowFieldIds.length > 0;
  const hasColumnFields = input.definition.columnFieldIds.length > 0;
  let includedRecordCount = 0;

  if (!hasRowFields) {
    rowLeafPaths.set(createPathKey(EMPTY_MEMBER_PATH), EMPTY_MEMBER_PATH);
  }
  if (!hasColumnFields) {
    columnLeafPaths.set(createPathKey(EMPTY_MEMBER_PATH), EMPTY_MEMBER_PATH);
  }

  for (const record of input.records) {
    if (!recordMatchesFilters(record, filters, numericBackend)) continue;
    includedRecordCount += 1;

    const rowPath = addRecordToAxisTree(
      rowTreeBuilder,
      input.definition.rowFieldIds,
      record,
      numericBackend,
    );
    const columnPath = addRecordToAxisTree(
      columnTreeBuilder,
      input.definition.columnFieldIds,
      record,
      numericBackend,
    );

    rowLeafPaths.set(createPathKey(rowPath), rowPath);
    columnLeafPaths.set(createPathKey(columnPath), columnPath);

    const rowScopes = hasRowFields
      ? [rowPath, EMPTY_MEMBER_PATH]
      : [EMPTY_MEMBER_PATH];
    const columnScopes = hasColumnFields
      ? [columnPath, EMPTY_MEMBER_PATH]
      : [EMPTY_MEMBER_PATH];

    for (const measure of input.definition.measures) {
      const value = readRecordValue(record, measure.sourceFieldId);
      for (const rowScope of rowScopes) {
        for (const columnScope of columnScopes) {
          addToAccumulator(
            accumulators,
            rowScope,
            columnScope,
            measure.id,
            value,
            numericBackend,
          );
        }
      }
    }
  }

  const orderedRowPaths = [...rowLeafPaths.values()];
  const orderedColumnPaths = [...columnLeafPaths.values()];
  const cells: PivotResultCell[] = [];
  const baseRole: PivotResultValueRole = hasRowFields || hasColumnFields
    ? "value"
    : "grandTotal";

  for (const rowPath of orderedRowPaths) {
    for (const columnPath of orderedColumnPaths) {
      appendResultCells(
        cells,
        accumulators,
        rowPath,
        columnPath,
        input.definition.measures,
        baseRole,
        numericBackend,
      );
    }
  }

  if (hasRowFields && hasColumnFields) {
    for (const rowPath of orderedRowPaths) {
      appendResultCells(
        cells,
        accumulators,
        rowPath,
        EMPTY_MEMBER_PATH,
        input.definition.measures,
        "rowGrandTotal",
        numericBackend,
      );
    }
  }

  if (hasRowFields && hasColumnFields) {
    for (const columnPath of orderedColumnPaths) {
      appendResultCells(
        cells,
        accumulators,
        EMPTY_MEMBER_PATH,
        columnPath,
        input.definition.measures,
        "columnGrandTotal",
        numericBackend,
      );
    }
  }

  if (hasRowFields || hasColumnFields) {
    appendResultCells(
      cells,
      accumulators,
      EMPTY_MEMBER_PATH,
      EMPTY_MEMBER_PATH,
      input.definition.measures,
      "grandTotal",
      numericBackend,
    );
  }

  return {
    rowTree: finalizeMemberTree(rowTreeBuilder.roots),
    columnTree: finalizeMemberTree(columnTreeBuilder.roots),
    measures: input.definition.measures.map((measure) => ({ ...measure })),
    cells,
    sourceRecordCount: input.records.length,
    includedRecordCount,
  };
}

function validateDefinition(
  fields: readonly PivotSourceField[],
  definition: PivotDefinition,
): void {
  const fieldIds = new Set<PivotFieldId>();
  for (const field of fields) {
    if (field.id.length === 0) {
      throw new PivotComputationError(
        "invalidDefinition",
        "Pivot source field ids must not be empty.",
      );
    }
    if (fieldIds.has(field.id)) {
      throw new PivotComputationError(
        "duplicateField",
        `Pivot source field id "${field.id}" is duplicated.`,
      );
    }
    fieldIds.add(field.id);
  }

  const axisFieldIds = new Set<PivotFieldId>();
  for (const fieldId of [...definition.rowFieldIds, ...definition.columnFieldIds]) {
    if (!fieldIds.has(fieldId)) {
      throw new PivotComputationError(
        "unknownField",
        `Pivot axis field "${fieldId}" does not exist in the source schema.`,
      );
    }
    if (axisFieldIds.has(fieldId)) {
      throw new PivotComputationError(
        "duplicateField",
        `Pivot axis field "${fieldId}" is used more than once.`,
      );
    }
    axisFieldIds.add(fieldId);
  }

  const filterIds = new Set<string>();
  for (const filter of definition.filters) {
    if (filter.id.length === 0) {
      throw new PivotComputationError(
        "invalidDefinition",
        "Pivot filter ids must not be empty.",
      );
    }
    if (filterIds.has(filter.id)) {
      throw new PivotComputationError(
        "duplicateFilter",
        `Pivot filter id "${filter.id}" is duplicated.`,
      );
    }
    filterIds.add(filter.id);

    if (!fieldIds.has(filter.fieldId)) {
      throw new PivotComputationError(
        "unknownField",
        `Pivot filter field "${filter.fieldId}" does not exist in the source schema.`,
      );
    }
    if (
      filter.kind !== "items"
      || (filter.mode !== "include" && filter.mode !== "exclude")
    ) {
      throw new PivotComputationError(
        "unsupportedFilter",
        `Pivot filter "${filter.id}" has an unsupported filter definition.`,
      );
    }
  }

  if (definition.measures.length === 0) {
    throw new PivotComputationError(
      "missingMeasure",
      "A pivot definition must contain at least one measure.",
    );
  }

  const measureIds = new Set<string>();
  for (const measure of definition.measures) {
    if (measure.id.length === 0) {
      throw new PivotComputationError(
        "invalidDefinition",
        "Pivot measure ids must not be empty.",
      );
    }
    if (measureIds.has(measure.id)) {
      throw new PivotComputationError(
        "duplicateMeasure",
        `Pivot measure id "${measure.id}" is duplicated.`,
      );
    }
    measureIds.add(measure.id);

    if (!fieldIds.has(measure.sourceFieldId)) {
      throw new PivotComputationError(
        "unknownField",
        `Pivot measure field "${measure.sourceFieldId}" does not exist in the source schema.`,
      );
    }
    if (!SUPPORTED_AGGREGATIONS.has(measure.summarizeBy)) {
      throw new PivotComputationError(
        "unsupportedAggregation",
        `Pivot aggregation "${measure.summarizeBy}" is not supported.`,
      );
    }
  }
}

function compilePivotFilters(
  filters: readonly PivotFilter[],
  numericBackend: NumericBackend,
): readonly CompiledPivotItemFilter[] {
  return filters.map((filter): CompiledPivotItemFilter => ({
    fieldId: filter.fieldId,
    mode: filter.mode,
    itemKeys: new Set(filter.items.map((item) => (
      createPivotItemKey(item, numericBackend)
    ))),
  }));
}

function recordMatchesFilters(
  record: PivotRecord,
  filters: readonly CompiledPivotItemFilter[],
  numericBackend: NumericBackend,
): boolean {
  return filters.every((filter) => {
    const itemKey = createPivotItemKey(
      readRecordValue(record, filter.fieldId),
      numericBackend,
    );
    const matches = filter.itemKeys.has(itemKey);
    return filter.mode === "include" ? matches : !matches;
  });
}

function createAxisTreeBuilder(): PivotAxisTreeBuilder {
  return {
    roots: [],
    rootByItemKey: new Map(),
  };
}

function addRecordToAxisTree(
  builder: PivotAxisTreeBuilder,
  fieldIds: readonly PivotFieldId[],
  record: PivotRecord,
  numericBackend: NumericBackend,
): readonly PivotMemberReference[] {
  const path: PivotMemberReference[] = [];
  const identityParts: PivotMemberIdentityPart[] = [];
  let siblings = builder.roots;
  let siblingByItemKey = builder.rootByItemKey;

  for (const fieldId of fieldIds) {
    const value = readRecordValue(record, fieldId);
    const itemKey = createPivotItemKey(value, numericBackend);
    const siblingKey = createSiblingKey(fieldId, itemKey);
    identityParts.push({ fieldId, itemKey });

    let node = siblingByItemKey.get(siblingKey);
    if (!node) {
      node = {
        id: createMemberId(identityParts),
        fieldId,
        value,
        recordCount: 0,
        children: [],
        childByItemKey: new Map(),
      };
      siblings.push(node);
      siblingByItemKey.set(siblingKey, node);
    }

    node.recordCount += 1;
    path.push({
      fieldId: node.fieldId,
      memberId: node.id,
      value: node.value,
    });
    siblings = node.children;
    siblingByItemKey = node.childByItemKey;
  }

  return path;
}

function createPivotItemKey(value: CellValue, numericBackend: NumericBackend): string {
  if (value === null) return "blank";
  if (isNumericValue(value)) {
    return `number:${numericBackend.toCanonicalString(value)}`;
  }
  if (typeof value === "string") return `string:${value.length}:${value}`;
  if (typeof value === "boolean") return `boolean:${value ? "true" : "false"}`;
  return `error:${value.type}`;
}

function createSiblingKey(fieldId: PivotFieldId, itemKey: string): string {
  return `${fieldId.length}:${fieldId}${itemKey.length}:${itemKey}`;
}

function createMemberId(parts: readonly PivotMemberIdentityPart[]): PivotMemberId {
  const identity = parts.map(({ fieldId, itemKey }) => (
    `${fieldId.length}:${fieldId}${itemKey.length}:${itemKey}`
  )).join("|");
  return `pivot-member:${identity}`;
}

function createPathKey(path: readonly PivotMemberReference[]): string {
  return JSON.stringify(path.map((member) => member.memberId));
}

function createAccumulatorKey(
  rowPath: readonly PivotMemberReference[],
  columnPath: readonly PivotMemberReference[],
  measureId: string,
): string {
  return JSON.stringify([
    rowPath.map((member) => member.memberId),
    columnPath.map((member) => member.memberId),
    measureId,
  ]);
}

function addToAccumulator(
  accumulators: Map<string, PivotAccumulator>,
  rowPath: readonly PivotMemberReference[],
  columnPath: readonly PivotMemberReference[],
  measureId: string,
  value: CellValue,
  numericBackend: NumericBackend,
): void {
  const key = createAccumulatorKey(rowPath, columnPath, measureId);
  let accumulator = accumulators.get(key);
  if (!accumulator) {
    accumulator = {
      sum: null,
      min: null,
      max: null,
      sourceRecordCount: 0,
      nonBlankValueCount: 0,
      numericValueCount: 0,
    };
    accumulators.set(key, accumulator);
  }

  accumulator.sourceRecordCount += 1;
  if (value !== null) {
    accumulator.nonBlankValueCount += 1;
  }
  if (!isNumericValue(value)) return;

  accumulator.sum = accumulator.sum === null
    ? value
    : numericBackend.add(accumulator.sum, value);
  if (accumulator.min === null || numericBackend.compare(value, accumulator.min) < 0) {
    accumulator.min = value;
  }
  if (accumulator.max === null || numericBackend.compare(value, accumulator.max) > 0) {
    accumulator.max = value;
  }
  accumulator.numericValueCount += 1;
}

function appendResultCells(
  cells: PivotResultCell[],
  accumulators: ReadonlyMap<string, PivotAccumulator>,
  rowPath: readonly PivotMemberReference[],
  columnPath: readonly PivotMemberReference[],
  measures: readonly PivotMeasure[],
  role: PivotResultValueRole,
  numericBackend: NumericBackend,
): void {
  for (const measure of measures) {
    cells.push(createResultCell(
      accumulators,
      rowPath,
      columnPath,
      measure,
      role,
      numericBackend,
    ));
  }
}

function createResultCell(
  accumulators: ReadonlyMap<string, PivotAccumulator>,
  rowPath: readonly PivotMemberReference[],
  columnPath: readonly PivotMemberReference[],
  measure: PivotMeasure,
  role: PivotResultValueRole,
  numericBackend: NumericBackend,
): PivotResultCell {
  const accumulator = accumulators.get(createAccumulatorKey(
    rowPath,
    columnPath,
    measure.id,
  ));
  return {
    value: finalizeAggregateValue(accumulator, measure.summarizeBy, numericBackend),
    role,
    coordinates: {
      row: rowPath.map(cloneMemberReference),
      column: columnPath.map(cloneMemberReference),
      measureId: measure.id,
    },
    sourceRecordCount: accumulator?.sourceRecordCount ?? 0,
    nonBlankValueCount: accumulator?.nonBlankValueCount ?? 0,
    numericValueCount: accumulator?.numericValueCount ?? 0,
  };
}

function finalizeAggregateValue(
  accumulator: PivotAccumulator | undefined,
  aggregation: PivotAggregation,
  numericBackend: NumericBackend,
): CellValue {
  if (!accumulator || accumulator.sourceRecordCount === 0) return null;

  switch (aggregation) {
    case "sum":
      return accumulator.sum ?? numericBackend.fromNumber(0);
    case "count":
      return numericBackend.fromNumber(accumulator.nonBlankValueCount);
    case "countNumbers":
      return numericBackend.fromNumber(accumulator.numericValueCount);
    case "average":
      return accumulator.sum === null
        ? null
        : numericBackend.div(
            accumulator.sum,
            numericBackend.fromNumber(accumulator.numericValueCount),
          );
    case "min":
      return accumulator.min;
    case "max":
      return accumulator.max;
  }
}

function cloneMemberReference(member: PivotMemberReference): PivotMemberReference {
  return {
    fieldId: member.fieldId,
    memberId: member.memberId,
    value: member.value,
  };
}

function finalizeMemberTree(
  nodes: readonly MutablePivotMemberNode[],
): readonly PivotMemberNode[] {
  return nodes.map((node): PivotMemberNode => ({
    id: node.id,
    fieldId: node.fieldId,
    value: node.value,
    recordCount: node.recordCount,
    children: finalizeMemberTree(node.children),
  }));
}

function readRecordValue(record: PivotRecord, fieldId: PivotFieldId): CellValue {
  return record[fieldId] ?? null;
}
