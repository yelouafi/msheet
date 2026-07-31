import { isError } from "@msheet/core/errors";
import {
  isNumericValue,
  type NumericBackend,
  type NumericValue,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import { comparePivotDateGroupingValues } from "../date-grouping";
import { getPivotGroupedMemberDisplayValue } from "../grouped-member-display";
import { getPivotManualGroupingMemberId } from "../manual-grouping";
import { comparePivotNumericGroupingValues } from "../numeric-grouping";
import type {
  PivotBaseAggregationResult,
  PreparedPivotComputationInput,
} from "./contracts";
import { projectPivotResult } from "./result-projection";
import {
  type PivotAggregation,
  type PivotFieldId,
  type PivotFilter,
  type PivotItemFilterMode,
  type PivotLabelFilterOperator,
  type PivotMeasure,
  type PivotMemberId,
  type PivotMemberNode,
  type PivotMemberReference,
  type PivotRecord,
  type PivotRankFilter,
  type PivotResult,
  type PivotResultCell,
  type PivotResultValueRole,
  type PivotSortDirection,
  type PivotSortRule,
  type PivotSourceField,
  type PivotValueFilter,
} from "../types";

interface MutablePivotMemberNode {
  id: PivotMemberId;
  fieldId: PivotFieldId;
  memberKey: string;
  value: CellValue;
  displayValue: CellValue;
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

export function computePivotBaseAggregation(
  input: PreparedPivotComputationInput,
): PivotBaseAggregationResult {
  return computeNormalizedPivotResult(
    input,
    input.numericBackend,
  ) as PivotBaseAggregationResult;
}

function computeNormalizedPivotResult(
  input: PreparedPivotComputationInput,
  numericBackend: NumericBackend,
): PivotResult {
  const recordFilters = compilePivotRecordFilters(
    input.definition.filters,
    numericBackend,
    input.locale,
  );
  const valueFilters = input.definition.filters.filter(
    (filter): filter is PivotValueFilter => filter.kind === "value",
  );
  const rankFilters = input.definition.filters.filter(
    (filter): filter is PivotRankFilter => filter.kind === "rank",
  );
  const sortRuleByFieldId = new Map(
    input.definition.sort.map((rule) => [rule.fieldId, rule]),
  );
  const valueDependentMeasureIdsByFieldId =
    new Map<string, Set<string>>();
  for (const rule of sortRuleByFieldId.values()) {
    if (rule.by.kind !== "value") continue;
    addValueDependentMeasureId(
      valueDependentMeasureIdsByFieldId,
      rule.fieldId,
      rule.by.measureId,
    );
  }
  for (const filter of valueFilters) {
    addValueDependentMeasureId(
      valueDependentMeasureIdsByFieldId,
      filter.fieldId,
      filter.measureId,
    );
  }
  for (const filter of rankFilters) {
    addValueDependentMeasureId(
      valueDependentMeasureIdsByFieldId,
      filter.fieldId,
      filter.measureId,
    );
  }
  const rowTreeBuilder = createAxisTreeBuilder();
  const columnTreeBuilder = createAxisTreeBuilder();
  const fieldById = new Map(input.fields.map((field) => [field.id, field]));
  const showItemsWithNoDataFieldIds = new Set(
    input.definition.showItemsWithNoDataFieldIds,
  );
  const sourceRowTreeBuilder = input.definition.rowFieldIds.some((fieldId) => (
    showItemsWithNoDataFieldIds.has(fieldId)
  ))
    ? createAxisTreeBuilder()
    : null;
  const sourceColumnTreeBuilder = input.definition.columnFieldIds.some(
    (fieldId) => showItemsWithNoDataFieldIds.has(fieldId),
  )
    ? createAxisTreeBuilder()
    : null;
  const accumulators = new Map<string, PivotAccumulator>();
  const hasRowFields = input.definition.rowFieldIds.length > 0;
  const hasColumnFields = input.definition.columnFieldIds.length > 0;
  let includedRecordCount = 0;

  for (const record of input.records) {
    if (sourceRowTreeBuilder) {
      addRecordToAxisTree(
        sourceRowTreeBuilder,
        input.definition.rowFieldIds,
        record,
        numericBackend,
        fieldById,
      );
    }
    if (sourceColumnTreeBuilder) {
      addRecordToAxisTree(
        sourceColumnTreeBuilder,
        input.definition.columnFieldIds,
        record,
        numericBackend,
        fieldById,
      );
    }
    if (
      !recordMatchesFilters(
        record,
        recordFilters,
        numericBackend,
        fieldById,
        input.locale,
      )
    ) {
      continue;
    }
    includedRecordCount += 1;

    const rowPath = addRecordToAxisTree(
      rowTreeBuilder,
      input.definition.rowFieldIds,
      record,
      numericBackend,
      fieldById,
    );
    const columnPath = addRecordToAxisTree(
      columnTreeBuilder,
      input.definition.columnFieldIds,
      record,
      numericBackend,
      fieldById,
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

      if (valueDependentMeasureIdsByFieldId.size > 0) {
        for (const rowPrefix of getProperPathPrefixes(rowPath)) {
          const fieldId = rowPrefix[rowPrefix.length - 1]?.fieldId;
          if (
            !fieldId
            || !valueDependentMeasureIdsByFieldId
              .get(fieldId)
              ?.has(measure.id)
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
            || !valueDependentMeasureIdsByFieldId
              .get(fieldId)
              ?.has(measure.id)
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

  const measureById = new Map(
    input.definition.measures.map((measure) => [measure.id, measure]),
  );
  if (valueFilters.length > 0) {
    const valueFilterByFieldId = new Map(
      valueFilters.map((filter) => [filter.fieldId, filter]),
    );
    filterPivotAxisTree(
      rowTreeBuilder.roots,
      EMPTY_MEMBER_PATH,
      "row",
      valueFilterByFieldId,
      measureById,
      accumulators,
      numericBackend,
    );
    filterPivotAxisTree(
      columnTreeBuilder.roots,
      EMPTY_MEMBER_PATH,
      "column",
      valueFilterByFieldId,
      measureById,
      accumulators,
      numericBackend,
    );
  }

  if (rankFilters.length > 0) {
    const rankFilterByFieldId = new Map(
      rankFilters.map((filter) => [filter.fieldId, filter]),
    );
    filterPivotAxisTreeByRank(
      rowTreeBuilder.roots,
      EMPTY_MEMBER_PATH,
      "row",
      rankFilterByFieldId,
      measureById,
      accumulators,
      numericBackend,
    );
    filterPivotAxisTreeByRank(
      columnTreeBuilder.roots,
      EMPTY_MEMBER_PATH,
      "column",
      rankFilterByFieldId,
      measureById,
      accumulators,
      numericBackend,
    );
  }

  if (showItemsWithNoDataFieldIds.size > 0) {
    const postAggregateFilterFieldIds = new Set([
      ...valueFilters.map((filter) => filter.fieldId),
      ...rankFilters.map((filter) => filter.fieldId),
    ]);
    if (sourceRowTreeBuilder) {
      mergePivotAxisItemsWithNoData(
        rowTreeBuilder.roots,
        sourceRowTreeBuilder.roots,
        showItemsWithNoDataFieldIds,
        postAggregateFilterFieldIds,
        recordFilters,
        numericBackend,
        fieldById,
        input.locale,
      );
    }
    if (sourceColumnTreeBuilder) {
      mergePivotAxisItemsWithNoData(
        columnTreeBuilder.roots,
        sourceColumnTreeBuilder.roots,
        showItemsWithNoDataFieldIds,
        postAggregateFilterFieldIds,
        recordFilters,
        numericBackend,
        fieldById,
        input.locale,
      );
    }
  }

  const dateGroupingFieldById = new Map(
    input.fields.flatMap((field) => (
      field.dateGrouping ? [[field.id, field] as const] : []
    )),
  );
  if (dateGroupingFieldById.size > 0) {
    sortPivotDateGroupedAxisTree(
      rowTreeBuilder.roots,
      dateGroupingFieldById,
      sortRuleByFieldId,
      input.locale,
    );
    sortPivotDateGroupedAxisTree(
      columnTreeBuilder.roots,
      dateGroupingFieldById,
      sortRuleByFieldId,
      input.locale,
    );
  }
  const numericGroupingFieldById = new Map(
    input.fields.flatMap((field) => (
      field.numericGrouping ? [[field.id, field] as const] : []
    )),
  );
  if (numericGroupingFieldById.size > 0) {
    sortPivotNumericGroupedAxisTree(
      rowTreeBuilder.roots,
      numericGroupingFieldById,
      sortRuleByFieldId,
      numericBackend,
    );
    sortPivotNumericGroupedAxisTree(
      columnTreeBuilder.roots,
      numericGroupingFieldById,
      sortRuleByFieldId,
      numericBackend,
    );
  }

  if (sortRuleByFieldId.size > 0) {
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
  const rowGroupPaths = hasRowFields
    ? flattenMutableGroupPaths(rowTreeBuilder.roots)
    : [];
  const columnGroupPaths = hasColumnFields
    ? flattenMutableGroupPaths(columnTreeBuilder.roots)
    : [];
  const automaticSubtotalFieldIds = new Set(
    input.definition.subtotals
      .filter((rule) => rule.mode === "automatic")
      .map((rule) => rule.fieldId),
  );
  const rowSubtotalPaths = hasRowFields
    ? flattenMutableSubtotalPaths(
        rowTreeBuilder.roots,
        automaticSubtotalFieldIds,
      )
    : [];
  const columnSubtotalPaths = hasColumnFields
    ? flattenMutableSubtotalPaths(
        columnTreeBuilder.roots,
        automaticSubtotalFieldIds,
      )
    : [];
  const hasPostAggregateFilters =
    valueFilters.length > 0 || rankFilters.length > 0;
  const resultAccumulators = (
    hasPostAggregateFilters
    || rowGroupPaths.length > 0
    || columnGroupPaths.length > 0
    || rowSubtotalPaths.length > 0
    || columnSubtotalPaths.length > 0
  )
    ? createVisibleResultAccumulators(
        accumulators,
        orderedRowPaths,
        orderedColumnPaths,
        rowGroupPaths,
        columnGroupPaths,
        input.definition.measures,
        hasRowFields,
        hasColumnFields,
        numericBackend,
      )
    : accumulators;
  const visibleIncludedRecordCount = hasPostAggregateFilters
    ? getVisibleIncludedRecordCount(
        resultAccumulators,
        input.definition.measures[0],
      )
    : includedRecordCount;
  return projectPivotResult({
    appendCells: (target, rowPath, columnPath, role) => {
      appendResultCells(
        target,
        resultAccumulators,
        rowPath,
        columnPath,
        input.definition.measures,
        role,
        numericBackend,
      );
    },
    columnGroupPaths,
    columnSubtotalPaths,
    finalizeColumnTree: () => finalizeMemberTree(columnTreeBuilder.roots),
    finalizeRowTree: () => finalizeMemberTree(rowTreeBuilder.roots),
    hasColumnFields,
    hasRowFields,
    includedRecordCount: visibleIncludedRecordCount,
    measures: input.definition.measures,
    orderedColumnPaths,
    orderedRowPaths,
    rowGroupPaths,
    rowSubtotalPaths,
    sourceRecordCount: input.records.length,
  });
}

function compilePivotRecordFilters(
  filters: readonly PivotFilter[],
  numericBackend: NumericBackend,
  locale?: string,
): readonly CompiledPivotFilter[] {
  return filters.flatMap((filter): readonly CompiledPivotFilter[] => {
    if (filter.kind === "label") {
      return [{
        kind: "label",
        fieldId: filter.fieldId,
        operator: filter.operator,
        value: normalizePivotLabelText(filter.value, locale),
      }];
    }
    if (filter.kind === "value" || filter.kind === "rank") return [];
    return [{
      kind: "items",
      fieldId: filter.fieldId,
      mode: filter.mode,
      itemKeys: new Set(filter.items.map((item) => (
        createPivotItemKey(item, numericBackend)
      ))),
    }];
  });
}

function recordMatchesFilters(
  record: PivotRecord,
  filters: readonly CompiledPivotFilter[],
  numericBackend: NumericBackend,
  fieldById: ReadonlyMap<PivotFieldId, PivotSourceField>,
  locale?: string,
): boolean {
  return filters.every((filter) => {
    const value = readRecordValue(record, filter.fieldId);
    if (filter.kind === "label") {
      return matchesPivotLabelFilter(
        createPivotLabelText(
          getPivotGroupedMemberDisplayValue(
            fieldById.get(filter.fieldId),
            value,
          ),
          numericBackend,
        ),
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
  fieldById: ReadonlyMap<PivotFieldId, PivotSourceField>,
): readonly PivotMemberReference[] {
  const path: PivotMemberReference[] = [];
  const identityParts: PivotMemberIdentityPart[] = [];
  let siblings = builder.roots;
  let siblingByItemKey = builder.rootByItemKey;

  for (const fieldId of fieldIds) {
    const value = readRecordValue(record, fieldId);
    const itemKey = createPivotMemberIdentityItemKey(
      fieldById.get(fieldId),
      value,
      numericBackend,
    );
    const siblingKey = createSiblingKey(fieldId, itemKey);
    identityParts.push({ fieldId, itemKey });

    let node = siblingByItemKey.get(siblingKey);
    if (!node) {
      node = {
        id: createMemberId(identityParts),
        fieldId,
        memberKey: itemKey,
        value,
        displayValue: getPivotGroupedMemberDisplayValue(
          fieldById.get(fieldId),
          value,
        ),
        recordCount: 0,
        children: [],
        childByItemKey: new Map(),
      };
      siblings.push(node);
      siblingByItemKey.set(siblingKey, node);
    }

    node.recordCount += 1;
    path.push(createMutableMemberReference(node));
    siblings = node.children;
    siblingByItemKey = node.childByItemKey;
  }

  return path;
}

function createPivotMemberIdentityItemKey(
  field: PivotSourceField | undefined,
  value: CellValue,
  numericBackend: NumericBackend,
): string {
  if (field?.manualGrouping && typeof value === "string") {
    const groupId = getPivotManualGroupingMemberId(value);
    if (groupId) return `manual-group:${groupId.length}:${groupId}`;
  }
  return createPivotItemKey(value, numericBackend);
}

function mergePivotAxisItemsWithNoData(
  targetNodes: MutablePivotMemberNode[],
  sourceNodes: readonly MutablePivotMemberNode[],
  showItemsWithNoDataFieldIds: ReadonlySet<PivotFieldId>,
  postAggregateFilterFieldIds: ReadonlySet<PivotFieldId>,
  recordFilters: readonly CompiledPivotFilter[],
  numericBackend: NumericBackend,
  fieldById: ReadonlyMap<PivotFieldId, PivotSourceField>,
  locale?: string,
): void {
  const targetById = new Map(targetNodes.map((node) => [node.id, node]));
  const orderedTargetNodes: MutablePivotMemberNode[] = [];
  for (const sourceNode of sourceNodes) {
    let targetNode = targetById.get(sourceNode.id);
    if (!targetNode) {
      if (
        !showItemsWithNoDataFieldIds.has(sourceNode.fieldId)
        || postAggregateFilterFieldIds.has(sourceNode.fieldId)
        || !pivotMemberMatchesOwnRecordFilters(
          sourceNode,
          recordFilters,
          numericBackend,
          fieldById,
          locale,
        )
      ) {
        continue;
      }
      targetNode = {
        id: sourceNode.id,
        fieldId: sourceNode.fieldId,
        memberKey: sourceNode.memberKey,
        value: sourceNode.value,
        displayValue: sourceNode.displayValue,
        recordCount: 0,
        children: [],
        childByItemKey: new Map(),
      };
      targetNodes.push(targetNode);
      targetById.set(targetNode.id, targetNode);
    }
    orderedTargetNodes.push(targetNode);
    mergePivotAxisItemsWithNoData(
      targetNode.children,
      sourceNode.children,
      showItemsWithNoDataFieldIds,
      postAggregateFilterFieldIds,
      recordFilters,
      numericBackend,
      fieldById,
      locale,
    );
  }
  const orderedIds = new Set(orderedTargetNodes.map((node) => node.id));
  orderedTargetNodes.push(
    ...targetNodes.filter((node) => !orderedIds.has(node.id)),
  );
  targetNodes.splice(0, targetNodes.length, ...orderedTargetNodes);
}

function pivotMemberMatchesOwnRecordFilters(
  member: Pick<MutablePivotMemberNode, "fieldId" | "value">,
  filters: readonly CompiledPivotFilter[],
  numericBackend: NumericBackend,
  fieldById: ReadonlyMap<PivotFieldId, PivotSourceField>,
  locale?: string,
): boolean {
  return filters.every((filter) => {
    if (filter.fieldId !== member.fieldId) return true;
    if (filter.kind === "label") {
      return matchesPivotLabelFilter(
        createPivotLabelText(
          getPivotGroupedMemberDisplayValue(
            fieldById.get(member.fieldId),
            member.value,
          ),
          numericBackend,
        ),
        filter.operator,
        filter.value,
        locale,
      );
    }
    const matches = filter.itemKeys.has(
      createPivotItemKey(member.value, numericBackend),
    );
    return filter.mode === "include" ? matches : !matches;
  });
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
    memberKey: member.memberKey,
    value: member.value,
    displayValue: member.displayValue,
  };
}

function createMutableMemberReference(
  node: MutablePivotMemberNode,
): PivotMemberReference {
  return {
    fieldId: node.fieldId,
    memberId: node.id,
    memberKey: node.memberKey,
    value: node.value,
    displayValue: node.displayValue,
  };
}

function finalizeMemberTree(
  nodes: readonly MutablePivotMemberNode[],
): readonly PivotMemberNode[] {
  return nodes.map((node): PivotMemberNode => ({
    id: node.id,
    fieldId: node.fieldId,
    memberKey: node.memberKey,
    value: node.value,
    displayValue: node.displayValue,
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
      createMutableMemberReference(node),
    ];
    return node.children.length > 0
      ? flattenMutableLeafPaths(node.children, path)
      : [path];
  });
}

function flattenMutableSubtotalPaths(
  nodes: readonly MutablePivotMemberNode[],
  subtotalFieldIds: ReadonlySet<string>,
  parentPath: readonly PivotMemberReference[] = EMPTY_MEMBER_PATH,
): readonly (readonly PivotMemberReference[])[] {
  return nodes.flatMap((node) => {
    const path = [
      ...parentPath,
      createMutableMemberReference(node),
    ];
    const childSubtotals = flattenMutableSubtotalPaths(
      node.children,
      subtotalFieldIds,
      path,
    );
    return node.children.length > 0 && subtotalFieldIds.has(node.fieldId)
      ? [...childSubtotals, path]
      : childSubtotals;
  });
}

function flattenMutableGroupPaths(
  nodes: readonly MutablePivotMemberNode[],
  parentPath: readonly PivotMemberReference[] = EMPTY_MEMBER_PATH,
): readonly (readonly PivotMemberReference[])[] {
  return nodes.flatMap((node) => {
    const path = [
      ...parentPath,
      createMutableMemberReference(node),
    ];
    return node.children.length > 0
      ? [
          path,
          ...flattenMutableGroupPaths(node.children, path),
        ]
      : [];
  });
}

function addValueDependentMeasureId(
  measureIdsByFieldId: Map<string, Set<string>>,
  fieldId: string,
  measureId: string,
): void {
  const measureIds = measureIdsByFieldId.get(fieldId) ?? new Set<string>();
  measureIds.add(measureId);
  measureIdsByFieldId.set(fieldId, measureIds);
}

function sortPivotDateGroupedAxisTree(
  nodes: MutablePivotMemberNode[],
  fieldById: ReadonlyMap<PivotFieldId, PivotSourceField>,
  explicitSortRuleByFieldId: ReadonlyMap<PivotFieldId, PivotSortRule>,
  locale?: string,
): void {
  for (const node of nodes) {
    sortPivotDateGroupedAxisTree(
      node.children,
      fieldById,
      explicitSortRuleByFieldId,
      locale,
    );
  }
  const field = nodes[0] ? fieldById.get(nodes[0].fieldId) : undefined;
  if (!field?.dateGrouping || explicitSortRuleByFieldId.has(field.id)) return;
  nodes.sort((left, right) => {
    if (left.value === null) return right.value === null ? 0 : 1;
    if (right.value === null) return -1;
    return comparePivotDateGroupingValues(
      field,
      left.value,
      right.value,
      locale,
    );
  });
}

function sortPivotNumericGroupedAxisTree(
  nodes: MutablePivotMemberNode[],
  fieldById: ReadonlyMap<PivotFieldId, PivotSourceField>,
  explicitSortRuleByFieldId: ReadonlyMap<PivotFieldId, PivotSortRule>,
  numericBackend: NumericBackend,
): void {
  for (const node of nodes) {
    sortPivotNumericGroupedAxisTree(
      node.children,
      fieldById,
      explicitSortRuleByFieldId,
      numericBackend,
    );
  }
  const field = nodes[0] ? fieldById.get(nodes[0].fieldId) : undefined;
  if (
    !field?.numericGrouping
    || explicitSortRuleByFieldId.has(field.id)
  ) {
    return;
  }
  nodes.sort((left, right) => {
    if (left.value === null) return right.value === null ? 0 : 1;
    if (right.value === null) return -1;
    return comparePivotNumericGroupingValues(
      field,
      left.value,
      right.value,
      numericBackend,
    );
  });
}

function filterPivotAxisTree(
  nodes: MutablePivotMemberNode[],
  parentPath: readonly PivotMemberReference[],
  axis: "row" | "column",
  valueFilterByFieldId: ReadonlyMap<string, PivotValueFilter>,
  measureById: ReadonlyMap<string, PivotMeasure>,
  accumulators: ReadonlyMap<string, PivotAccumulator>,
  numericBackend: NumericBackend,
): void {
  const retainedNodes: MutablePivotMemberNode[] = [];
  for (const node of nodes) {
    const nodePath = [
      ...parentPath,
      createMutableMemberReference(node),
    ];
    const hadChildren = node.children.length > 0;
    filterPivotAxisTree(
      node.children,
      nodePath,
      axis,
      valueFilterByFieldId,
      measureById,
      accumulators,
      numericBackend,
    );
    if (hadChildren) {
      node.recordCount = node.children.reduce(
        (count, child) => count + child.recordCount,
        0,
      );
      if (node.children.length === 0) continue;
    }

    const filter = valueFilterByFieldId.get(node.fieldId);
    if (filter) {
      const measure = measureById.get(filter.measureId);
      if (!measure) continue;
      const accumulator = accumulators.get(createAccumulatorKey(
        axis === "row" ? nodePath : EMPTY_MEMBER_PATH,
        axis === "column" ? nodePath : EMPTY_MEMBER_PATH,
        measure.id,
      ));
      const value = finalizeAggregateValue(
        accumulator,
        measure.summarizeBy,
        numericBackend,
      );
      if (!matchesPivotValueFilter(value, filter, numericBackend)) {
        continue;
      }
    }
    retainedNodes.push(node);
  }

  nodes.splice(0, nodes.length, ...retainedNodes);
}

function filterPivotAxisTreeByRank(
  nodes: MutablePivotMemberNode[],
  parentPath: readonly PivotMemberReference[],
  axis: "row" | "column",
  rankFilterByFieldId: ReadonlyMap<string, PivotRankFilter>,
  measureById: ReadonlyMap<string, PivotMeasure>,
  accumulators: ReadonlyMap<string, PivotAccumulator>,
  numericBackend: NumericBackend,
): void {
  const hasChildLevel = nodes.some((node) => node.children.length > 0);
  for (const node of nodes) {
    const nodePath = [
      ...parentPath,
      createMutableMemberReference(node),
    ];
    filterPivotAxisTreeByRank(
      node.children,
      nodePath,
      axis,
      rankFilterByFieldId,
      measureById,
      accumulators,
      numericBackend,
    );
    if (hasChildLevel) {
      node.recordCount = node.children.reduce(
        (count, child) => count + child.recordCount,
        0,
      );
    }
  }

  const candidates = hasChildLevel
    ? nodes.filter((node) => node.children.length > 0)
    : [...nodes];
  const filter = candidates[0]
    ? rankFilterByFieldId.get(candidates[0].fieldId)
    : undefined;
  if (!filter) {
    nodes.splice(0, nodes.length, ...candidates);
    return;
  }

  const measure = measureById.get(filter.measureId);
  if (!measure) {
    nodes.splice(0, nodes.length);
    return;
  }
  const ranked = candidates.flatMap((node, sourceIndex) => {
    const nodePath = [
      ...parentPath,
      createMutableMemberReference(node),
    ];
    const accumulator = accumulators.get(createAccumulatorKey(
      axis === "row" ? nodePath : EMPTY_MEMBER_PATH,
      axis === "column" ? nodePath : EMPTY_MEMBER_PATH,
      measure.id,
    ));
    const value = finalizeAggregateValue(
      accumulator,
      measure.summarizeBy,
      numericBackend,
    );
    return isNumericValue(value)
      ? [{ node, sourceIndex, value }]
      : [];
  });
  ranked.sort((left, right) => {
    const comparison = numericBackend.compare(left.value, right.value);
    if (comparison !== 0) {
      return filter.direction === "top" ? -comparison : comparison;
    }
    return left.sourceIndex - right.sourceIndex;
  });
  const retainedIds = new Set(
    ranked.slice(0, filter.count).map(({ node }) => node.id),
  );
  nodes.splice(
    0,
    nodes.length,
    ...candidates.filter((node) => retainedIds.has(node.id)),
  );
}

function matchesPivotValueFilter(
  value: CellValue,
  filter: PivotValueFilter,
  numericBackend: NumericBackend,
): boolean {
  if (!isNumericValue(value)) return false;
  const comparison = numericBackend.compare(value, filter.value);
  switch (filter.operator) {
    case "equals":
      return comparison === 0;
    case "notEquals":
      return comparison !== 0;
    case "greaterThan":
      return comparison > 0;
    case "greaterThanOrEqual":
      return comparison >= 0;
    case "lessThan":
      return comparison < 0;
    case "lessThanOrEqual":
      return comparison <= 0;
    case "between":
      return comparison >= 0
        && numericBackend.compare(value, filter.secondValue!) <= 0;
    case "notBetween":
      return comparison < 0
        || numericBackend.compare(value, filter.secondValue!) > 0;
  }
}

function createVisibleResultAccumulators(
  source: ReadonlyMap<string, PivotAccumulator>,
  rowPaths: readonly (readonly PivotMemberReference[])[],
  columnPaths: readonly (readonly PivotMemberReference[])[],
  rowAggregatePaths: readonly (readonly PivotMemberReference[])[],
  columnAggregatePaths: readonly (readonly PivotMemberReference[])[],
  measures: readonly PivotMeasure[],
  hasRowFields: boolean,
  hasColumnFields: boolean,
  numericBackend: NumericBackend,
): ReadonlyMap<string, PivotAccumulator> {
  const result = new Map(source);
  const rowAggregateGroups = rowAggregatePaths.map((path) => ({
    path,
    leafPaths: rowPaths.filter((candidate) => (
      isPivotMemberPathPrefix(path, candidate)
    )),
  }));
  const columnAggregateGroups = columnAggregatePaths.map((path) => ({
    path,
    leafPaths: columnPaths.filter((candidate) => (
      isPivotMemberPathPrefix(path, candidate)
    )),
  }));
  for (const measure of measures) {
    if (hasRowFields && hasColumnFields) {
      for (const rowPath of rowPaths) {
        replaceMergedAccumulator(
          result,
          createAccumulatorKey(rowPath, EMPTY_MEMBER_PATH, measure.id),
          mergeVisibleAccumulators(
            source,
            columnPaths.map((columnPath) => (
              createAccumulatorKey(rowPath, columnPath, measure.id)
            )),
            numericBackend,
          ),
        );
      }
      for (const columnPath of columnPaths) {
        replaceMergedAccumulator(
          result,
          createAccumulatorKey(EMPTY_MEMBER_PATH, columnPath, measure.id),
          mergeVisibleAccumulators(
            source,
            rowPaths.map((rowPath) => (
              createAccumulatorKey(rowPath, columnPath, measure.id)
            )),
            numericBackend,
          ),
        );
      }
      replaceMergedAccumulator(
        result,
        createAccumulatorKey(
          EMPTY_MEMBER_PATH,
          EMPTY_MEMBER_PATH,
          measure.id,
        ),
        mergeVisibleAccumulators(
          source,
          rowPaths.flatMap((rowPath) => (
            columnPaths.map((columnPath) => (
              createAccumulatorKey(rowPath, columnPath, measure.id)
            ))
          )),
          numericBackend,
        ),
      );
    } else {
      const visibleKeys = hasRowFields
        ? rowPaths.map((rowPath) => (
            createAccumulatorKey(rowPath, EMPTY_MEMBER_PATH, measure.id)
          ))
        : columnPaths.map((columnPath) => (
            createAccumulatorKey(EMPTY_MEMBER_PATH, columnPath, measure.id)
          ));
      replaceMergedAccumulator(
        result,
        createAccumulatorKey(
          EMPTY_MEMBER_PATH,
          EMPTY_MEMBER_PATH,
          measure.id,
        ),
        mergeVisibleAccumulators(source, visibleKeys, numericBackend),
      );
    }

    for (const rowAggregate of rowAggregateGroups) {
      for (const columnPath of columnPaths) {
        replaceMergedAccumulator(
          result,
          createAccumulatorKey(
            rowAggregate.path,
            columnPath,
            measure.id,
          ),
          mergeVisibleAccumulators(
            source,
            rowAggregate.leafPaths.map((rowPath) => (
              createAccumulatorKey(rowPath, columnPath, measure.id)
            )),
            numericBackend,
          ),
        );
      }
      if (hasColumnFields) {
        replaceMergedAccumulator(
          result,
          createAccumulatorKey(
            rowAggregate.path,
            EMPTY_MEMBER_PATH,
            measure.id,
          ),
          mergeVisibleAccumulators(
            source,
            rowAggregate.leafPaths.flatMap((rowPath) => (
              columnPaths.map((columnPath) => (
                createAccumulatorKey(rowPath, columnPath, measure.id)
              ))
            )),
            numericBackend,
          ),
        );
      }
    }

    for (const columnAggregate of columnAggregateGroups) {
      for (const rowPath of rowPaths) {
        replaceMergedAccumulator(
          result,
          createAccumulatorKey(
            rowPath,
            columnAggregate.path,
            measure.id,
          ),
          mergeVisibleAccumulators(
            source,
            columnAggregate.leafPaths.map((columnPath) => (
              createAccumulatorKey(rowPath, columnPath, measure.id)
            )),
            numericBackend,
          ),
        );
      }
      if (hasRowFields) {
        replaceMergedAccumulator(
          result,
          createAccumulatorKey(
            EMPTY_MEMBER_PATH,
            columnAggregate.path,
            measure.id,
          ),
          mergeVisibleAccumulators(
            source,
            rowPaths.flatMap((rowPath) => (
              columnAggregate.leafPaths.map((columnPath) => (
                createAccumulatorKey(rowPath, columnPath, measure.id)
              ))
            )),
            numericBackend,
          ),
        );
      }
    }

    for (const rowAggregate of rowAggregateGroups) {
      for (const columnAggregate of columnAggregateGroups) {
        replaceMergedAccumulator(
          result,
          createAccumulatorKey(
            rowAggregate.path,
            columnAggregate.path,
            measure.id,
          ),
          mergeVisibleAccumulators(
            source,
            rowAggregate.leafPaths.flatMap((rowPath) => (
              columnAggregate.leafPaths.map((columnPath) => (
                createAccumulatorKey(rowPath, columnPath, measure.id)
              ))
            )),
            numericBackend,
          ),
        );
      }
    }
  }
  return result;
}

function isPivotMemberPathPrefix(
  prefix: readonly PivotMemberReference[],
  path: readonly PivotMemberReference[],
): boolean {
  return prefix.length <= path.length
    && prefix.every((member, index) => member.memberId === path[index]?.memberId);
}

function mergeVisibleAccumulators(
  source: ReadonlyMap<string, PivotAccumulator>,
  keys: readonly string[],
  numericBackend: NumericBackend,
): PivotAccumulator | undefined {
  let merged: PivotAccumulator | undefined;
  for (const key of keys) {
    const accumulator = source.get(key);
    if (!accumulator) continue;
    merged = merged
      ? mergePivotAccumulators(merged, accumulator, numericBackend)
      : clonePivotAccumulator(accumulator);
  }
  return merged;
}

function mergePivotAccumulators(
  target: PivotAccumulator,
  source: PivotAccumulator,
  numericBackend: NumericBackend,
): PivotAccumulator {
  return {
    sum: target.sum === null
      ? source.sum
      : source.sum === null
        ? target.sum
        : numericBackend.add(target.sum, source.sum),
    min: target.min === null
      ? source.min
      : source.min === null
        ? target.min
        : numericBackend.compare(target.min, source.min) <= 0
          ? target.min
          : source.min,
    max: target.max === null
      ? source.max
      : source.max === null
        ? target.max
        : numericBackend.compare(target.max, source.max) >= 0
          ? target.max
          : source.max,
    sourceRecordCount:
      target.sourceRecordCount + source.sourceRecordCount,
    nonBlankValueCount:
      target.nonBlankValueCount + source.nonBlankValueCount,
    numericValueCount:
      target.numericValueCount + source.numericValueCount,
  };
}

function clonePivotAccumulator(
  accumulator: PivotAccumulator,
): PivotAccumulator {
  return { ...accumulator };
}

function replaceMergedAccumulator(
  result: Map<string, PivotAccumulator>,
  key: string,
  accumulator: PivotAccumulator | undefined,
): void {
  if (accumulator) {
    result.set(key, accumulator);
  } else {
    result.delete(key);
  }
}

function getVisibleIncludedRecordCount(
  accumulators: ReadonlyMap<string, PivotAccumulator>,
  measure: PivotMeasure | undefined,
): number {
  if (!measure) return 0;
  return accumulators.get(createAccumulatorKey(
    EMPTY_MEMBER_PATH,
    EMPTY_MEMBER_PATH,
    measure.id,
  ))?.sourceRecordCount ?? 0;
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
        createMutableMemberReference(node),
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
    createMutableMemberReference(left),
  ];
  const rightPath = [
    ...parentPath,
    createMutableMemberReference(right),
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
