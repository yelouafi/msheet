import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { isNumericValue, type NumericValue } from "@msheet/core/numeric";
import {
  DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
  isPivotPercentageShowValuesAs,
  type PivotMeasure,
  type PivotMemberReference,
  type PivotPercentageShowValuesAs,
  type PivotResult,
  type PivotResultCell,
} from "../types";
import { clonePivotCellValue } from "../value";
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
      isPivotPercentageShowValuesAs(measure.showValuesAs)
        ? [[measure.id, measure.showValuesAs] as const]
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
    const denominatorCoordinates = getDenominatorCoordinates(
      cell,
      calculation,
    );
    const denominator = baseCellByCoordinates.get(
      createPivotValueCoordinatesKey(
        cell.coordinates.measureId,
        denominatorCoordinates.row,
        denominatorCoordinates.column,
      ),
    )?.value ?? null;
    return {
      ...cell,
      value: calculatePercentage(
        cell.value,
        denominator,
        numericBackend,
      ),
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
  return isPivotPercentageShowValuesAs(measure.showValuesAs)
    && !measure.displayFormat
    ? {
        ...measure,
        displayFormat: DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
      }
    : measure;
}

function getDenominatorCoordinates(
  cell: PivotResultCell,
  calculation: PivotPercentageShowValuesAs,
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
