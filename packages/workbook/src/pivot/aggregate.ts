import { isError } from "@msheet/core/errors";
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
  type PivotLabelFilterOperator,
  type PivotMeasure,
  type PivotMemberId,
  type PivotMemberNode,
  type PivotMemberReference,
  type PivotRecord,
  type PivotResult,
  type PivotResultCell,
  type PivotResultValueRole,
  type PivotSortDirection,
  type PivotSortRule,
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
  kind: "items";
  fieldId: PivotFieldId;
  mode: PivotItemFilterMode;
  itemKeys: ReadonlySet<string>;
}

interface CompiledPivotLabelFilter {
  kind: "label";
  fieldId: PivotFieldId;
  operator: PivotLabelFilterOperator;
  value: string;
}

type CompiledPivotFilter =
  | CompiledPivotItemFilter
  | CompiledPivotLabelFilter;

const EMPTY_MEMBER_PATH: readonly PivotMemberReference[] = [];
const SUPPORTED_AGGREGATIONS: ReadonlySet<PivotAggregation> = new Set([
  "sum",
  "count",
  "countNumbers",
  "average",
  "min",
  "max",
]);
const SUPPORTED_LABEL_FILTER_OPERATORS:
ReadonlySet<PivotLabelFilterOperator> = new Set([
  "equals",
  "notEquals",
  "beginsWith",
  "endsWith",
  "contains",
  "doesNotContain",
]);

export function computePivotResult(input: ComputePivotResultInput): PivotResult {
  validateDefinition(input.fields, input.definition);

  const numericBackend = input.numericBackend ?? numberBackend;
  const filters = compilePivotFilters(
    input.definition.filters,
    numericBackend,
    input.locale,
  );
  const sortRuleByFieldId = new Map(
    (input.definition.sort ?? []).map((rule) => [rule.fieldId, rule]),
  );
  const valueSortMeasureIdByFieldId = new Map(
    [...sortRuleByFieldId.values()].flatMap((rule) => (
      rule.by.kind === "value"
        ? [[rule.fieldId, rule.by.measureId] as const]
        : []
    )),
  );
  const rowTreeBuilder = createAxisTreeBuilder();
  const columnTreeBuilder = createAxisTreeBuilder();
  const accumulators = new Map<string, PivotAccumulator>();
  const hasRowFields = input.definition.rowFieldIds.length > 0;
  const hasColumnFields = input.definition.columnFieldIds.length > 0;
  let includedRecordCount = 0;

  for (const record of input.records) {
    if (!recordMatchesFilters(record, filters, numericBackend, input.locale)) {
      continue;
    }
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

      if (valueSortMeasureIdByFieldId.size > 0) {
        for (const rowPrefix of getProperPathPrefixes(rowPath)) {
          const fieldId = rowPrefix[rowPrefix.length - 1]?.fieldId;
          if (
            !fieldId
            || valueSortMeasureIdByFieldId.get(fieldId) !== measure.id
          ) {
            continue;
          }
          addToAccumulator(
            accumulators,
            rowPrefix,
            EMPTY_MEMBER_PATH,
            measure.id,
            value,
            numericBackend,
          );
        }
        for (const columnPrefix of getProperPathPrefixes(columnPath)) {
          const fieldId = columnPrefix[columnPrefix.length - 1]?.fieldId;
          if (
            !fieldId
            || valueSortMeasureIdByFieldId.get(fieldId) !== measure.id
          ) {
            continue;
          }
          addToAccumulator(
            accumulators,
            EMPTY_MEMBER_PATH,
            columnPrefix,
            measure.id,
            value,
            numericBackend,
          );
        }
      }
    }
  }

  if (sortRuleByFieldId.size > 0) {
    const measureById = new Map(
      input.definition.measures.map((measure) => [measure.id, measure]),
    );
    const collator = new Intl.Collator(input.locale, {
      numeric: true,
      sensitivity: "base",
    });
    sortPivotAxisTree(
      rowTreeBuilder.roots,
      EMPTY_MEMBER_PATH,
      "row",
      sortRuleByFieldId,
      measureById,
      accumulators,
      numericBackend,
      collator,
    );
    sortPivotAxisTree(
      columnTreeBuilder.roots,
      EMPTY_MEMBER_PATH,
      "column",
      sortRuleByFieldId,
      measureById,
      accumulators,
      numericBackend,
      collator,
    );
  }

  const orderedRowPaths = hasRowFields
    ? flattenMutableLeafPaths(rowTreeBuilder.roots)
    : [EMPTY_MEMBER_PATH];
  const orderedColumnPaths = hasColumnFields
    ? flattenMutableLeafPaths(columnTreeBuilder.roots)
    : [EMPTY_MEMBER_PATH];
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
  const labelFilterFieldIds = new Set<string>();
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
    if (filter.kind === "items") {
      if (filter.mode === "include" || filter.mode === "exclude") continue;
      throw new PivotComputationError(
        "unsupportedFilter",
        `Pivot filter "${filter.id}" has an unsupported filter definition.`,
      );
    }
    if (!axisFieldIds.has(filter.fieldId)) {
      throw new PivotComputationError(
        "unknownField",
        `Pivot label filter field "${filter.fieldId}" is not placed on an axis.`,
      );
    }
    if (labelFilterFieldIds.has(filter.fieldId)) {
      throw new PivotComputationError(
        "duplicateFilter",
        `Pivot label filter field "${filter.fieldId}" is used more than once.`,
      );
    }
    labelFilterFieldIds.add(filter.fieldId);
    if (
      !SUPPORTED_LABEL_FILTER_OPERATORS.has(filter.operator)
      || typeof filter.value !== "string"
      || filter.value.trim().length === 0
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

  const sortFieldIds = new Set<string>();
  for (const rule of definition.sort ?? []) {
    if (sortFieldIds.has(rule.fieldId)) {
      throw new PivotComputationError(
        "duplicateSort",
        `Pivot sort field "${rule.fieldId}" is used more than once.`,
      );
    }
    sortFieldIds.add(rule.fieldId);

    if (!axisFieldIds.has(rule.fieldId)) {
      throw new PivotComputationError(
        "unknownField",
        `Pivot sort field "${rule.fieldId}" is not placed on an axis.`,
      );
    }
    if (
      rule.direction !== "ascending"
      && rule.direction !== "descending"
    ) {
      throw new PivotComputationError(
        "unsupportedSort",
        `Pivot sort field "${rule.fieldId}" has an unsupported direction.`,
      );
    }
    if (rule.by.kind === "label") continue;
    if (rule.by.kind !== "value") {
      throw new PivotComputationError(
        "unsupportedSort",
        `Pivot sort field "${rule.fieldId}" has an unsupported sort definition.`,
      );
    }
    if (!measureIds.has(rule.by.measureId)) {
      throw new PivotComputationError(
        "unknownMeasure",
        `Pivot sort measure "${rule.by.measureId}" does not exist.`,
      );
    }
  }
}

function compilePivotFilters(
  filters: readonly PivotFilter[],
  numericBackend: NumericBackend,
  locale?: string,
): readonly CompiledPivotFilter[] {
  return filters.map((filter): CompiledPivotFilter => {
    if (filter.kind === "label") {
      return {
        kind: "label",
        fieldId: filter.fieldId,
        operator: filter.operator,
        value: normalizePivotLabelText(filter.value, locale),
      };
    }
    return {
      kind: "items",
      fieldId: filter.fieldId,
      mode: filter.mode,
      itemKeys: new Set(filter.items.map((item) => (
        createPivotItemKey(item, numericBackend)
      ))),
    };
  });
}

function recordMatchesFilters(
  record: PivotRecord,
  filters: readonly CompiledPivotFilter[],
  numericBackend: NumericBackend,
  locale?: string,
): boolean {
  return filters.every((filter) => {
    const value = readRecordValue(record, filter.fieldId);
    if (filter.kind === "label") {
      return matchesPivotLabelFilter(
        createPivotLabelText(value, numericBackend),
        filter.operator,
        filter.value,
        locale,
      );
    }
    const itemKey = createPivotItemKey(
      value,
      numericBackend,
    );
    const matches = filter.itemKeys.has(itemKey);
    return filter.mode === "include" ? matches : !matches;
  });
}

function matchesPivotLabelFilter(
  label: string,
  operator: PivotLabelFilterOperator,
  value: string,
  locale?: string,
): boolean {
  const normalizedLabel = normalizePivotLabelText(label, locale);
  switch (operator) {
    case "equals":
      return normalizedLabel === value;
    case "notEquals":
      return normalizedLabel !== value;
    case "beginsWith":
      return normalizedLabel.startsWith(value);
    case "endsWith":
      return normalizedLabel.endsWith(value);
    case "contains":
      return normalizedLabel.includes(value);
    case "doesNotContain":
      return !normalizedLabel.includes(value);
  }
}

function normalizePivotLabelText(value: string, locale?: string): string {
  return locale ? value.toLocaleLowerCase(locale) : value.toLocaleLowerCase();
}

function createPivotLabelText(
  value: CellValue,
  numericBackend: NumericBackend,
): string {
  if (value === null) return "";
  if (isNumericValue(value)) {
    return String(numericBackend.toApproxNumber(value));
  }
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "string") return value;
  return value.toString();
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

function getProperPathPrefixes(
  path: readonly PivotMemberReference[],
): readonly (readonly PivotMemberReference[])[] {
  const prefixes: PivotMemberReference[][] = [];
  for (let length = 1; length < path.length; length += 1) {
    prefixes.push(path.slice(0, length).map(cloneMemberReference));
  }
  return prefixes;
}

function flattenMutableLeafPaths(
  nodes: readonly MutablePivotMemberNode[],
  parentPath: readonly PivotMemberReference[] = EMPTY_MEMBER_PATH,
): readonly (readonly PivotMemberReference[])[] {
  return nodes.flatMap((node) => {
    const path = [
      ...parentPath,
      {
        fieldId: node.fieldId,
        memberId: node.id,
        value: node.value,
      },
    ];
    return node.children.length > 0
      ? flattenMutableLeafPaths(node.children, path)
      : [path];
  });
}

function sortPivotAxisTree(
  nodes: MutablePivotMemberNode[],
  parentPath: readonly PivotMemberReference[],
  axis: "row" | "column",
  sortRuleByFieldId: ReadonlyMap<string, PivotSortRule>,
  measureById: ReadonlyMap<string, PivotMeasure>,
  accumulators: ReadonlyMap<string, PivotAccumulator>,
  numericBackend: NumericBackend,
  collator: Intl.Collator,
): void {
  const rule = nodes[0]
    ? sortRuleByFieldId.get(nodes[0].fieldId)
    : undefined;
  if (rule) {
    const measure = rule.by.kind === "value"
      ? measureById.get(rule.by.measureId)
      : undefined;
    const originalIndex = new Map(
      nodes.map((node, index) => [node.id, index]),
    );
    nodes.sort((left, right) => {
      const comparison = comparePivotMembers(
        left,
        right,
        parentPath,
        axis,
        rule,
        measure,
        accumulators,
        numericBackend,
        collator,
      );
      return comparison !== 0
        ? comparison
        : (originalIndex.get(left.id) ?? 0) - (originalIndex.get(right.id) ?? 0);
    });
  }

  for (const node of nodes) {
    sortPivotAxisTree(
      node.children,
      [
        ...parentPath,
        {
          fieldId: node.fieldId,
          memberId: node.id,
          value: node.value,
        },
      ],
      axis,
      sortRuleByFieldId,
      measureById,
      accumulators,
      numericBackend,
      collator,
    );
  }
}

function comparePivotMembers(
  left: MutablePivotMemberNode,
  right: MutablePivotMemberNode,
  parentPath: readonly PivotMemberReference[],
  axis: "row" | "column",
  rule: PivotSortRule,
  measure: PivotMeasure | undefined,
  accumulators: ReadonlyMap<string, PivotAccumulator>,
  numericBackend: NumericBackend,
  collator: Intl.Collator,
): number {
  if (rule.by.kind === "label") {
    return comparePivotSortValues(
      left.value,
      right.value,
      rule.direction,
      numericBackend,
      collator,
    );
  }
  if (!measure) return 0;

  const leftPath = [
    ...parentPath,
    { fieldId: left.fieldId, memberId: left.id, value: left.value },
  ];
  const rightPath = [
    ...parentPath,
    { fieldId: right.fieldId, memberId: right.id, value: right.value },
  ];
  const leftAccumulator = accumulators.get(createAccumulatorKey(
    axis === "row" ? leftPath : EMPTY_MEMBER_PATH,
    axis === "column" ? leftPath : EMPTY_MEMBER_PATH,
    measure.id,
  ));
  const rightAccumulator = accumulators.get(createAccumulatorKey(
    axis === "row" ? rightPath : EMPTY_MEMBER_PATH,
    axis === "column" ? rightPath : EMPTY_MEMBER_PATH,
    measure.id,
  ));
  return comparePivotSortValues(
    finalizeAggregateValue(
      leftAccumulator,
      measure.summarizeBy,
      numericBackend,
    ),
    finalizeAggregateValue(
      rightAccumulator,
      measure.summarizeBy,
      numericBackend,
    ),
    rule.direction,
    numericBackend,
    collator,
  );
}

function comparePivotSortValues(
  left: CellValue,
  right: CellValue,
  direction: PivotSortDirection,
  numericBackend: NumericBackend,
  collator: Intl.Collator,
): number {
  const leftBlank = left === null || left === "";
  const rightBlank = right === null || right === "";
  if (leftBlank || rightBlank) {
    if (leftBlank && rightBlank) return 0;
    return leftBlank ? 1 : -1;
  }

  const leftRank = getPivotSortValueRank(left);
  const rightRank = getPivotSortValueRank(right);
  if (leftRank !== rightRank) return leftRank - rightRank;

  let comparison = 0;
  if (typeof left === "boolean" && typeof right === "boolean") {
    comparison = Number(left) - Number(right);
  } else if (isNumericValue(left) && isNumericValue(right)) {
    comparison = numericBackend.compare(left, right);
  } else if (isError(left) && isError(right)) {
    comparison = collator.compare(left.toString(), right.toString());
  } else {
    comparison = collator.compare(String(left), String(right));
  }
  return direction === "ascending" ? comparison : -comparison;
}

function getPivotSortValueRank(value: CellValue): number {
  if (isNumericValue(value)) return 0;
  if (typeof value === "string") return 1;
  if (typeof value === "boolean") return 2;
  if (isError(value)) return 3;
  return 4;
}

function readRecordValue(record: PivotRecord, fieldId: PivotFieldId): CellValue {
  return record[fieldId] ?? null;
}
