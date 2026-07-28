import {
  isNumericValue,
  numberBackend,
  type NumericBackend,
  type NumericValue,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import {
  PivotComputationError,
  type ComputePivotResultInput,
  type PivotDefinition,
  type PivotFieldId,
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

interface PivotSumAccumulator {
  sum: NumericValue | null;
  sourceRecordCount: number;
  numericValueCount: number;
}

interface PivotMemberIdentityPart {
  fieldId: PivotFieldId;
  itemKey: string;
}

export function computePivotResult(input: ComputePivotResultInput): PivotResult {
  validateDefinition(input.fields, input.definition);

  const numericBackend = input.numericBackend ?? numberBackend;
  const rowTreeBuilder = createAxisTreeBuilder();
  const columnTreeBuilder = createAxisTreeBuilder();
  const rowLeafPaths = new Map<string, readonly PivotMemberReference[]>();
  const columnLeafPaths = new Map<string, readonly PivotMemberReference[]>();
  const accumulators = new Map<string, PivotSumAccumulator>();
  const measure = input.definition.measure;

  for (const record of input.records) {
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

    const value = readRecordValue(record, measure.sourceFieldId);
    addToAccumulator(accumulators, rowPath, columnPath, measure.id, value, numericBackend);
    addToAccumulator(accumulators, rowPath, [], measure.id, value, numericBackend);
    addToAccumulator(accumulators, [], columnPath, measure.id, value, numericBackend);
    addToAccumulator(accumulators, [], [], measure.id, value, numericBackend);
  }

  const orderedRowPaths = [...rowLeafPaths.values()];
  const orderedColumnPaths = [...columnLeafPaths.values()];
  const cells: PivotResultCell[] = [];

  for (const rowPath of orderedRowPaths) {
    for (const columnPath of orderedColumnPaths) {
      cells.push(createResultCell(
        accumulators,
        rowPath,
        columnPath,
        measure.id,
        "value",
      ));
    }
  }

  for (const rowPath of orderedRowPaths) {
    cells.push(createResultCell(
      accumulators,
      rowPath,
      [],
      measure.id,
      "rowGrandTotal",
    ));
  }

  for (const columnPath of orderedColumnPaths) {
    cells.push(createResultCell(
      accumulators,
      [],
      columnPath,
      measure.id,
      "columnGrandTotal",
    ));
  }

  cells.push(createResultCell(
    accumulators,
    [],
    [],
    measure.id,
    "grandTotal",
  ));

  return {
    rowTree: finalizeMemberTree(rowTreeBuilder.roots),
    columnTree: finalizeMemberTree(columnTreeBuilder.roots),
    measures: [{ ...measure }],
    cells,
    sourceRecordCount: input.records.length,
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

  if (definition.rowFieldIds.length === 0 || definition.columnFieldIds.length === 0) {
    throw new PivotComputationError(
      "missingAxis",
      "The first pivot slice requires at least one row field and one column field.",
    );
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

  if (definition.measure.id.length === 0) {
    throw new PivotComputationError(
      "invalidDefinition",
      "Pivot measure ids must not be empty.",
    );
  }
  if (!fieldIds.has(definition.measure.sourceFieldId)) {
    throw new PivotComputationError(
      "unknownField",
      `Pivot measure field "${definition.measure.sourceFieldId}" does not exist in the source schema.`,
    );
  }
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
  accumulators: Map<string, PivotSumAccumulator>,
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
      sourceRecordCount: 0,
      numericValueCount: 0,
    };
    accumulators.set(key, accumulator);
  }

  accumulator.sourceRecordCount += 1;
  if (!isNumericValue(value)) return;

  accumulator.sum = accumulator.sum === null
    ? value
    : numericBackend.add(accumulator.sum, value);
  accumulator.numericValueCount += 1;
}

function createResultCell(
  accumulators: ReadonlyMap<string, PivotSumAccumulator>,
  rowPath: readonly PivotMemberReference[],
  columnPath: readonly PivotMemberReference[],
  measureId: string,
  role: PivotResultValueRole,
): PivotResultCell {
  const accumulator = accumulators.get(createAccumulatorKey(rowPath, columnPath, measureId));
  return {
    value: accumulator?.sum ?? null,
    role,
    coordinates: {
      row: rowPath.map(cloneMemberReference),
      column: columnPath.map(cloneMemberReference),
      measureId,
    },
    sourceRecordCount: accumulator?.sourceRecordCount ?? 0,
    numericValueCount: accumulator?.numericValueCount ?? 0,
  };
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

