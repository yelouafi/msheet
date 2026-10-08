import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";

export interface SpreadsheetStatusBarReadModel {
  /** True when producing exact summaries would exceed the bounded scan budget. */
  limitReached?: boolean;
  mode: "edit" | "ready";
  selection: SpreadsheetStatusBarSelectionReadModel | null;
}

export interface SpreadsheetStatusBarSelectionReadModel {
  average: number | null;
  countNonBlank: number;
  countNumbers: number;
  /** Shared workbook display format for numeric source cells, when unambiguous. */
  displayFormat?: string;
  maximum: number | null;
  minimum: number | null;
  sum: number | null;
}

/** Materialized samples only; no workbook or session mutation capability. */
export interface StatusBarCellSample {
  readonly value: CellValue | {readonly kind: "error"; readonly type: string; readonly message?: string};
  readonly displayFormat?: string;
}

export function summarizeStatusBarCells(cells: Iterable<StatusBarCellSample>): SpreadsheetStatusBarSelectionReadModel | null {
  let countNonBlank = 0;
  let countNumbers = 0;
  let maximum: number | null = null;
  let minimum: number | null = null;
  let sum = 0;
  let commonDisplayFormat: string | undefined;
  let hasNumericDisplayFormat = false;
  let hasMixedNumericDisplayFormats = false;
  for (const {value, displayFormat} of cells) {
    if (value === null) continue;
    countNonBlank += 1;
    if (!isNumericValue(value)) continue;
    const number = numericToApproxNumber(value);
    countNumbers += 1;
    sum += number;
    minimum = minimum === null ? number : Math.min(minimum, number);
    maximum = maximum === null ? number : Math.max(maximum, number);
    if (countNumbers === 1) {
      commonDisplayFormat = displayFormat;
      hasNumericDisplayFormat = displayFormat !== undefined;
    } else if (displayFormat !== commonDisplayFormat) {
      hasMixedNumericDisplayFormats = true;
    }
  }

  if (countNonBlank === 0) return null;
  return {
    average: countNumbers > 0 ? sum / countNumbers : null,
    countNonBlank,
    countNumbers,
    ...(hasNumericDisplayFormat && !hasMixedNumericDisplayFormats
      ? { displayFormat: commonDisplayFormat }
      : {}),
    maximum,
    minimum,
    sum: countNumbers > 0 ? sum : null,
  };
}
