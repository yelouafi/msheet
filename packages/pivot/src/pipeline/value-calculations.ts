import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { reservePivotCells } from "../allocation";
import { isNumericValue, type NumericValue } from "@msheet/core/numeric";
import {
  DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
  isPivotBaseItemValueCalculation,
  isPivotPercentageValueCalculation,
  type PivotBaseItemValueCalculation,
  type PivotBaseFieldValueCalculation,
  type PivotMeasure,
  type PivotMemberNode,
  type PivotMemberReference,
  type PivotPercentageValueCalculationKind,
  type PivotResult,
  type PivotResultCell,
} from "../types";
import {
  arePivotCellValuesEqual,
  clonePivotCellValue,
} from "../value";
import type { PivotValueCalculationInput } from "./contracts";

/**
 * Applies measure-level calculations after filtering and base aggregation.
 *
 * Denominators always come from the untouched base result, so one calculated
 * measure cannot affect another and value/rank filters retain base-value
 * semantics.
 */
export function applyPivotValueCalculations({
  baseResult,
  definition,
  numericBackend,
  allocation,
}: PivotValueCalculationInput): PivotResult {
  const calculationByMeasureId = new Map(
    definition.measures.flatMap((measure) => (
      measure.valueCalculation
      && measure.valueCalculation.kind !== "normal"
        ? [[measure.id, measure.valueCalculation] as const]
        : []
    )),
  );
  if (calculationByMeasureId.size === 0) return baseResult;
  reservePivotCells(allocation, baseResult.cells.length + baseResult.groupCells.length);

  const baseCellByCoordinates = new Map(
    [...baseResult.cells, ...baseResult.groupCells]
      .filter((cell) => (
        calculationByMeasureId.has(cell.coordinates.measureId)
      ))
      .map((cell) => [
        createPivotValueCoordinatesKey(
          cell.coordinates.measureId,
          cell.coordinates.row,
          cell.coordinates.column,
        ),
        cell,
      ]),
  );
  const runningTotalByCoordinates = new Map<
    string,
    PivotResultCell["value"]
  >();
  const rankByCoordinates = new Map<
    string,
    PivotResultCell["value"]
  >();
  const transformCell = (cell: PivotResultCell): PivotResultCell => {
    const calculation = calculationByMeasureId.get(
      cell.coordinates.measureId,
    );
    if (!calculation) return cell;
    if (
      calculation.kind === "rankSmallestToLargest"
      || calculation.kind === "rankLargestToSmallest"
    ) {
      return {
        ...cell,
        value: calculateRank(
          cell,
          calculation,
          definition.rowFieldIds,
          definition.columnFieldIds,
          baseResult.rowTree,
          baseResult.columnTree,
          baseCellByCoordinates,
          rankByCoordinates,
          numericBackend,
        ),
      };
    }
    if (
      calculation.kind === "runningTotal"
      || calculation.kind === "percentRunningTotal"
    ) {
      return {
        ...cell,
        value: calculateRunningValue(
          cell,
          calculation,
          definition.rowFieldIds,
          definition.columnFieldIds,
          baseResult.rowTree,
          baseResult.columnTree,
          baseCellByCoordinates,
          runningTotalByCoordinates,
          numericBackend,
        ),
      };
    }
    const comparisonCoordinates = isPivotBaseItemValueCalculation(calculation)
      ? getBaseItemComparisonCoordinates(
          cell,
          calculation,
          definition.rowFieldIds,
          definition.columnFieldIds,
          baseResult.rowTree,
          baseResult.columnTree,
          numericBackend,
        )
      : getPercentageDenominatorCoordinates(cell, calculation.kind);
    const comparison = comparisonCoordinates
      ? baseCellByCoordinates.get(
          createPivotValueCoordinatesKey(
            cell.coordinates.measureId,
            comparisonCoordinates.row,
            comparisonCoordinates.column,
          ),
        )?.value ?? null
      : null;
    return {
      ...cell,
      value: calculation.kind === "differenceFrom"
        ? calculateDifference(cell.value, comparison, numericBackend)
        : calculation.kind === "percentDifferenceFrom"
          ? calculatePercentDifference(cell.value, comparison, numericBackend)
          : calculatePercentage(cell.value, comparison, numericBackend),
    };
  };

  return {
    ...baseResult,
    measures: baseResult.measures.map(withDefaultPercentDisplayFormat),
    cells: baseResult.cells.map(transformCell),
    groupCells: baseResult.groupCells.map(transformCell),
  };
}

function calculateRank(
  cell: PivotResultCell,
  calculation: Extract<
    PivotBaseFieldValueCalculation,
    { kind: "rankSmallestToLargest" | "rankLargestToSmallest" }
  >,
  rowFieldIds: readonly string[],
  columnFieldIds: readonly string[],
  rowTree: readonly PivotMemberNode[],
  columnTree: readonly PivotMemberNode[],
  baseCellByCoordinates: ReadonlyMap<string, PivotResultCell>,
  rankByCoordinates: Map<string, PivotResultCell["value"]>,
  numericBackend: PivotValueCalculationInput["numericBackend"],
): PivotResultCell["value"] {
  const rowFieldIndex = rowFieldIds.indexOf(calculation.baseFieldId);
  const columnFieldIndex = columnFieldIds.indexOf(calculation.baseFieldId);
  const isRowAxis = rowFieldIndex >= 0;
  const axisCoordinates = isRowAxis
    ? cell.coordinates.row
    : cell.coordinates.column;
  const fieldIndex = isRowAxis ? rowFieldIndex : columnFieldIndex;
  if (
    fieldIndex < 0
    || axisCoordinates[fieldIndex]?.fieldId !== calculation.baseFieldId
  ) {
    return null;
  }

  const currentKey = createPivotValueCoordinatesKey(
    cell.coordinates.measureId,
    cell.coordinates.row,
    cell.coordinates.column,
  );
  if (rankByCoordinates.has(currentKey)) {
    return clonePivotCellValue(rankByCoordinates.get(currentKey) ?? null);
  }

  const series = resolveBaseFieldAxisSeries(
    axisCoordinates,
    isRowAxis ? rowTree : columnTree,
    fieldIndex,
  );
  if (!series) return null;

  const numericEntries: {
    key: string;
    value: NumericValue;
  }[] = [];
  for (const sibling of series.siblings) {
    const peer = createPeerAxisCoordinates(
      axisCoordinates,
      fieldIndex,
      sibling,
      numericBackend,
    );
    if (!peer) continue;
    const coordinates = isRowAxis
      ? { row: peer, column: cell.coordinates.column }
      : { row: cell.coordinates.row, column: peer };
    const key = createPivotValueCoordinatesKey(
      cell.coordinates.measureId,
      coordinates.row,
      coordinates.column,
    );
    const value = baseCellByCoordinates.get(key)?.value ?? null;
    if (isNumericValue(value)) {
      numericEntries.push({ key, value });
    } else {
      rankByCoordinates.set(
        key,
        typeof value === "object"
          ? clonePivotCellValue(value)
          : null,
      );
    }
  }

  numericEntries.sort((left, right) => (
    calculation.kind === "rankLargestToSmallest"
      ? numericBackend.compare(right.value, left.value)
      : numericBackend.compare(left.value, right.value)
  ));
  let previousValue: NumericValue | null = null;
  let previousRank = 0;
  for (let index = 0; index < numericEntries.length; index += 1) {
    const entry = numericEntries[index]!;
    const rank = previousValue !== null
      && numericBackend.equals(previousValue, entry.value)
      ? previousRank
      : index + 1;
    rankByCoordinates.set(
      entry.key,
      numericBackend.fromNumber(rank),
    );
    previousValue = entry.value;
    previousRank = rank;
  }

  return clonePivotCellValue(rankByCoordinates.get(currentKey) ?? null);
}

function calculateRunningValue(
  cell: PivotResultCell,
  calculation: Extract<
    PivotBaseFieldValueCalculation,
    { kind: "runningTotal" | "percentRunningTotal" }
  >,
  rowFieldIds: readonly string[],
  columnFieldIds: readonly string[],
  rowTree: readonly PivotMemberNode[],
  columnTree: readonly PivotMemberNode[],
  baseCellByCoordinates: ReadonlyMap<string, PivotResultCell>,
  runningTotalByCoordinates: Map<string, PivotResultCell["value"]>,
  numericBackend: PivotValueCalculationInput["numericBackend"],
): PivotResultCell["value"] {
  const rowFieldIndex = rowFieldIds.indexOf(calculation.baseFieldId);
  const columnFieldIndex = columnFieldIds.indexOf(calculation.baseFieldId);
  const axisCoordinates = rowFieldIndex >= 0
    ? cell.coordinates.row
    : cell.coordinates.column;
  const fieldIndex = rowFieldIndex >= 0
    ? rowFieldIndex
    : columnFieldIndex;
  if (
    fieldIndex < 0
    || axisCoordinates[fieldIndex]?.fieldId !== calculation.baseFieldId
  ) {
    return calculation.kind === "percentRunningTotal"
      ? calculatePercentage(cell.value, cell.value, numericBackend)
      : clonePivotCellValue(cell.value);
  }

  const series = resolveBaseFieldAxisSeries(
    axisCoordinates,
    rowFieldIndex >= 0 ? rowTree : columnTree,
    fieldIndex,
  );
  if (!series) return null;

  const runningTotal = calculateRunningTotalAtSeriesIndex(
    series.currentIndex,
    axisCoordinates,
    fieldIndex,
    rowFieldIndex >= 0,
    cell,
    series,
    baseCellByCoordinates,
    runningTotalByCoordinates,
    numericBackend,
  );
  if (calculation.kind === "runningTotal") return runningTotal;

  const scopeTotal = calculateRunningTotalAtSeriesIndex(
    series.siblings.length - 1,
    axisCoordinates,
    fieldIndex,
    rowFieldIndex >= 0,
    cell,
    series,
    baseCellByCoordinates,
    runningTotalByCoordinates,
    numericBackend,
  );
  return calculatePercentage(runningTotal, scopeTotal, numericBackend);
}

function calculateRunningTotalAtSeriesIndex(
  targetIndex: number,
  axisCoordinates: readonly PivotMemberReference[],
  fieldIndex: number,
  isRowAxis: boolean,
  cell: PivotResultCell,
  series: {
    siblings: readonly PivotMemberNode[];
    currentIndex: number;
  },
  baseCellByCoordinates: ReadonlyMap<string, PivotResultCell>,
  runningTotalByCoordinates: Map<string, PivotResultCell["value"]>,
  numericBackend: PivotValueCalculationInput["numericBackend"],
): PivotResultCell["value"] {
  const pending: {
    key: string;
    value: PivotResultCell["value"];
  }[] = [];
  let total: NumericValue | null = null;
  for (let index = targetIndex; index >= 0; index -= 1) {
    const peer = createPeerAxisCoordinates(
      axisCoordinates,
      fieldIndex,
      series.siblings[index]!,
      numericBackend,
    );
    if (!peer) continue;
    const coordinates = isRowAxis
      ? { row: peer, column: cell.coordinates.column }
      : { row: cell.coordinates.row, column: peer };
    const key = createPivotValueCoordinatesKey(
      cell.coordinates.measureId,
      coordinates.row,
      coordinates.column,
    );
    if (runningTotalByCoordinates.has(key)) {
      const cached = runningTotalByCoordinates.get(key) ?? null;
      total = isNumericValue(cached) ? cached : null;
      if (cached !== null && !isNumericValue(cached)) {
        for (const entry of pending) {
          runningTotalByCoordinates.set(
            entry.key,
            clonePivotCellValue(cached),
          );
        }
        return clonePivotCellValue(cached);
      }
      break;
    }
    pending.push({
      key,
      value: baseCellByCoordinates.get(key)?.value ?? null,
    });
  }

  for (let index = pending.length - 1; index >= 0; index -= 1) {
    const entry = pending[index]!;
    const value = entry.value;
    if (value !== null) {
      if (!isNumericValue(value)) {
        if (typeof value !== "object") return null;
        const error = clonePivotCellValue(value);
        for (let rest = index; rest >= 0; rest -= 1) {
          runningTotalByCoordinates.set(
            pending[rest]!.key,
            clonePivotCellValue(error),
          );
        }
        return error;
      }
      total = total === null
        ? value
        : numericBackend.add(total, value);
    }
    runningTotalByCoordinates.set(entry.key, total);
  }
  return total;
}

function withDefaultPercentDisplayFormat(
  measure: PivotMeasure,
): PivotMeasure {
  return isPivotPercentageValueCalculation(measure.valueCalculation)
    && !measure.displayFormat
    ? {
        ...measure,
        displayFormat: DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
      }
    : measure;
}

function getPercentageDenominatorCoordinates(
  cell: PivotResultCell,
  calculation: Exclude<
    PivotPercentageValueCalculationKind,
    "percentDifferenceFrom" | "percentRunningTotal"
  >,
): {
  row: readonly PivotMemberReference[];
  column: readonly PivotMemberReference[];
} {
  switch (calculation) {
    case "percentOfGrandTotal":
      return { row: [], column: [] };
    case "percentOfRowTotal":
      return { row: cell.coordinates.row, column: [] };
    case "percentOfColumnTotal":
      return { row: [], column: cell.coordinates.column };
    case "percentOfParentRowTotal":
      return {
        row: cell.coordinates.row.slice(0, -1),
        column: cell.coordinates.column,
      };
    case "percentOfParentColumnTotal":
      return {
        row: cell.coordinates.row,
        column: cell.coordinates.column.slice(0, -1),
      };
  }
}

function getBaseItemComparisonCoordinates(
  cell: PivotResultCell,
  calculation: PivotBaseItemValueCalculation,
  rowFieldIds: readonly string[],
  columnFieldIds: readonly string[],
  rowTree: readonly PivotMemberNode[],
  columnTree: readonly PivotMemberNode[],
  numericBackend: PivotValueCalculationInput["numericBackend"],
): {
  row: readonly PivotMemberReference[];
  column: readonly PivotMemberReference[];
} | null {
  const rowFieldIndex = rowFieldIds.indexOf(calculation.baseFieldId);
  const columnFieldIndex = columnFieldIds.indexOf(calculation.baseFieldId);
  if (rowFieldIndex >= 0) {
    const row = resolveDifferenceFromAxisCoordinates(
      cell.coordinates.row,
      rowTree,
      rowFieldIndex,
      calculation,
      numericBackend,
    );
    return row
      ? { row, column: cell.coordinates.column }
      : null;
  }
  if (columnFieldIndex >= 0) {
    const column = resolveDifferenceFromAxisCoordinates(
      cell.coordinates.column,
      columnTree,
      columnFieldIndex,
      calculation,
      numericBackend,
    );
    return column
      ? { row: cell.coordinates.row, column }
      : null;
  }
  return null;
}

function resolveDifferenceFromAxisCoordinates(
  coordinates: readonly PivotMemberReference[],
  tree: readonly PivotMemberNode[],
  fieldIndex: number,
  calculation: PivotBaseItemValueCalculation,
  numericBackend: PivotValueCalculationInput["numericBackend"],
): readonly PivotMemberReference[] | null {
  const currentMember = coordinates[fieldIndex];
  if (!currentMember || currentMember.fieldId !== calculation.baseFieldId) {
    return null;
  }

  let siblings = tree;
  for (let index = 0; index < fieldIndex; index += 1) {
    const ancestor = coordinates[index];
    if (!ancestor) return null;
    const ancestorNode = siblings.find(
      (node) => node.id === ancestor.memberId,
    );
    if (!ancestorNode) return null;
    siblings = ancestorNode.children;
  }

  const currentIndex = siblings.findIndex(
    (node) => node.id === currentMember.memberId,
  );
  if (currentIndex < 0) return null;
  const baseItem = calculation.baseItem;
  const comparisonNode = baseItem.kind === "previous"
    ? siblings[currentIndex - 1]
    : baseItem.kind === "next"
      ? siblings[currentIndex + 1]
      : siblings.find((node) => arePivotCellValuesEqual(
          node.value,
          baseItem.value,
          numericBackend,
        ));
  if (!comparisonNode) return null;

  return createPeerAxisCoordinates(
    coordinates,
    fieldIndex,
    comparisonNode,
    numericBackend,
  );
}

function resolveBaseFieldAxisSeries(
  coordinates: readonly PivotMemberReference[],
  tree: readonly PivotMemberNode[],
  fieldIndex: number,
): {
  siblings: readonly PivotMemberNode[];
  currentIndex: number;
} | null {
  const currentMember = coordinates[fieldIndex];
  if (!currentMember) return null;

  let siblings = tree;
  for (let index = 0; index < fieldIndex; index += 1) {
    const ancestor = coordinates[index];
    if (!ancestor) return null;
    const ancestorNode = siblings.find(
      (node) => node.id === ancestor.memberId,
    );
    if (!ancestorNode) return null;
    siblings = ancestorNode.children;
  }

  const currentIndex = siblings.findIndex(
    (node) => node.id === currentMember.memberId,
  );
  if (currentIndex < 0) return null;

  return { siblings, currentIndex };
}

function createPeerAxisCoordinates(
  coordinates: readonly PivotMemberReference[],
  fieldIndex: number,
  peerNode: PivotMemberNode,
  numericBackend: PivotValueCalculationInput["numericBackend"],
): readonly PivotMemberReference[] | null {
  const nextCoordinates = coordinates.slice(0, fieldIndex);
  nextCoordinates.push(toMemberReference(peerNode));
  let peerAncestor = peerNode;
  for (let index = fieldIndex + 1; index < coordinates.length; index += 1) {
    const currentDescendant = coordinates[index];
    if (!currentDescendant) return null;
    const peerDescendant = peerAncestor.children.find((node) => (
      node.fieldId === currentDescendant.fieldId
      && arePivotCellValuesEqual(
        node.value,
        currentDescendant.value,
        numericBackend,
      )
    ));
    if (!peerDescendant) return null;
    nextCoordinates.push(toMemberReference(peerDescendant));
    peerAncestor = peerDescendant;
  }
  return nextCoordinates;
}

function toMemberReference(node: PivotMemberNode): PivotMemberReference {
  return {
    fieldId: node.fieldId,
    memberId: node.id,
    memberKey: node.memberKey,
    value: node.value,
    displayValue: node.displayValue,
  };
}

function createPivotValueCoordinatesKey(
  measureId: string,
  row: readonly PivotMemberReference[],
  column: readonly PivotMemberReference[],
): string {
  return JSON.stringify([
    measureId,
    row.map((member) => member.memberId),
    column.map((member) => member.memberId),
  ]);
}

function calculatePercentage(
  value: PivotResultCell["value"],
  denominator: PivotResultCell["value"],
  numericBackend: PivotValueCalculationInput["numericBackend"],
): PivotResultCell["value"] {
  if (value === null || denominator === null) return null;
  if (!isNumericValue(value)) return clonePivotCellValue(value);
  if (!isNumericValue(denominator)) {
    return typeof denominator === "object"
      ? clonePivotCellValue(denominator)
      : null;
  }
  if (numericBackend.isZero(denominator)) {
    return new SpreadsheetError(ErrorType.DIV0);
  }
  return numericBackend.div(
    value as NumericValue,
    denominator as NumericValue,
  );
}

function calculateDifference(
  value: PivotResultCell["value"],
  comparison: PivotResultCell["value"],
  numericBackend: PivotValueCalculationInput["numericBackend"],
): PivotResultCell["value"] {
  if (value === null || comparison === null) return null;
  if (!isNumericValue(value)) return clonePivotCellValue(value);
  if (!isNumericValue(comparison)) {
    return typeof comparison === "object"
      ? clonePivotCellValue(comparison)
      : null;
  }
  return numericBackend.sub(value, comparison);
}

function calculatePercentDifference(
  value: PivotResultCell["value"],
  comparison: PivotResultCell["value"],
  numericBackend: PivotValueCalculationInput["numericBackend"],
): PivotResultCell["value"] {
  if (value === null || comparison === null) return null;
  if (!isNumericValue(value)) return clonePivotCellValue(value);
  if (!isNumericValue(comparison)) {
    return typeof comparison === "object"
      ? clonePivotCellValue(comparison)
      : null;
  }
  if (numericBackend.isZero(comparison)) {
    return new SpreadsheetError(ErrorType.DIV0);
  }
  return numericBackend.div(
    numericBackend.sub(value, comparison),
    comparison,
  );
}
