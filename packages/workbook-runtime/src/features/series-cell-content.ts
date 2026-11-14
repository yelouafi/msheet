import {formatSeriesValue, type ParsedSeriesInput} from "@msheet/core/autofill-series";
import {resolveNumericSeparators, type NumericBackend} from "@msheet/core/numeric";
import type {CalculationBudget} from "../model/calculation-limits";
import type {CellContent, WorkbookSettings} from "../model/workbook";
import type {Immutable} from "../internal/owned-data";
import type {CellSource} from "@msheet/core/types";
import {storeValue} from "../model/value";

/** Series arithmetic owns the numeric value. Input spelling is presentation,
 * and must never be reparsed to recover the serial (dates hide fractions and
 * times hide whole days). The existing transfer path owns the cell's format. */
export function createSeriesCellContent(series: ParsedSeriesInput, settings: Immutable<WorkbookSettings>,
  budget: CalculationBudget, numericBackend: NumericBackend, seedSource: Immutable<Exclude<CellSource, {kind: "formula"}>> | undefined): Immutable<CellContent> {
  const {kind, value} = series;
  const canonical = numericBackend.toCanonicalString(value);
  const input = kind === "number"
    ? canonical.replace(".", resolveNumericSeparators(settings).decimalSeparator)
    : formatSeriesValue(value, numericBackend, kind, settings.locale, settings.dateOrderPreference, settings.decimalSeparator, settings.thousandsSeparator);
  budget.charge("maxExpressionSteps", input.length);
  const fractionDigits = canonical.split("e")[0].split(".")[1]?.length ?? 0;
  return {kind: "literal", input, value: storeValue(value), source: seedSource?.kind !== "temporal"
    ? {kind: "number", fractionDigits, isPercent: false}
    : {kind: "temporal", temporalKind: seedSource.temporalKind}};
}
