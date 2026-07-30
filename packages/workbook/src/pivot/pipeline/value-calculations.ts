import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { isNumericValue, type NumericValue } from "@msheet/core/numeric";
import {
  DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
  isPivotBaseItemValueCalculation,
  isPivotPercentageValueCalculation,
  type PivotBaseItemValueCalculation,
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
  const transformCell = (cell: PivotResultCell): PivotResultCell => {
    const calculation = calculationByMeasureId.get(
      cell.coordinates.measureId,
    );
    if (!calculation) return cell;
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
    "percentDifferenceFrom"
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

  const nextCoordinates = coordinates.slice(0, fieldIndex);
  nextCoordinates.push(toMemberReference(comparisonNode));
  let comparisonAncestor = comparisonNode;
  for (let index = fieldIndex + 1; index < coordinates.length; index += 1) {
    const currentDescendant = coordinates[index];
    if (!currentDescendant) return null;
    const comparisonDescendant = comparisonAncestor.children.find((node) => (
      node.fieldId === currentDescendant.fieldId
      && arePivotCellValuesEqual(
        node.value,
        currentDescendant.value,
        numericBackend,
      )
    ));
    if (!comparisonDescendant) return null;
    nextCoordinates.push(toMemberReference(comparisonDescendant));
    comparisonAncestor = comparisonDescendant;
  }
  return nextCoordinates;
}

function toMemberReference(node: PivotMemberNode): PivotMemberReference {
  return {
    fieldId: node.fieldId,
    memberId: node.id,
    value: node.value,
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
