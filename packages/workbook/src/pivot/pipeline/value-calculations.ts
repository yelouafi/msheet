import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { isNumericValue, type NumericValue } from "@msheet/core/numeric";
import {
  DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
  type PivotMeasure,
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
  const calculatedMeasureIds = new Set(
    definition.measures
      .filter((measure) => (
        measure.showValuesAs === "percentOfGrandTotal"
      ))
      .map((measure) => measure.id),
  );
  if (calculatedMeasureIds.size === 0) return baseResult;

  const grandTotalByMeasureId = new Map(
    baseResult.cells
      .filter((cell) => (
        cell.role === "grandTotal"
        && cell.coordinates.row.length === 0
        && cell.coordinates.column.length === 0
      ))
      .map((cell) => [cell.coordinates.measureId, cell.value]),
  );
  const transformCell = (cell: PivotResultCell): PivotResultCell => {
    if (!calculatedMeasureIds.has(cell.coordinates.measureId)) return cell;
    const denominator = grandTotalByMeasureId.get(
      cell.coordinates.measureId,
    ) ?? null;
    return {
      ...cell,
      value: calculatePercentOfGrandTotal(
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
  return measure.showValuesAs === "percentOfGrandTotal"
      && !measure.displayFormat
    ? {
        ...measure,
        displayFormat: DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT,
      }
    : measure;
}

function calculatePercentOfGrandTotal(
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
