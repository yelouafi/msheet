import type {ParsedSeriesInput} from "@msheet/core/autofill-series";
import {reconstructStoredTemporalInput} from "@msheet/core/temporal";
import {resolveNumericSeparators, type NumericBackend} from "@msheet/core/numeric";
import type {CalculationBudget} from "../model/calculation-limits";
import type {CellContent, WorkbookSettings} from "../model/workbook";
import type {Immutable} from "../internal/owned-data";
import type {CellSource} from "@msheet/core/types";
import {storeValue} from "../model/value";

/** Reconstruct temporal series input without reparsing presentation
 * text. The existing transfer path owns the cell's format. */
export function createSeriesCellContent(series: ParsedSeriesInput, settings: Immutable<WorkbookSettings>,
  budget: CalculationBudget, numericBackend: NumericBackend, seedSource: Immutable<Exclude<CellSource, {kind: "formula"}>> | undefined): Immutable<CellContent> {
  const {kind, value} = series;
  const canonical = numericBackend.toCanonicalString(value);
  const reconstructed = kind === "number" ? undefined
    : reconstructStoredTemporalInput(value.value, kind, settings.locale, settings.dateOrderPreference, settings.decimalSeparator);
  const input = reconstructed?.input ?? canonical.replace(".", resolveNumericSeparators(settings).decimalSeparator);
  // Series arithmetic owns the value. Only settle floating-point noise, never
  // genuine sub-millisecond precision; stored input is non-authoritative.
  const storedValue = reconstructed && seedSource?.kind === "temporal"
    && Math.abs(reconstructed.serialNumber - value.value) * 86_400_000 < 1e-6
    ? {...value, value: reconstructed.serialNumber} : value;
  budget.charge("maxExpressionSteps", input.length);
  const fractionDigits = canonical.split("e")[0].split(".")[1]?.length ?? 0;
  return {kind: "literal", input, value: storeValue(storedValue), source: seedSource?.kind !== "temporal"
    ? {kind: "number", fractionDigits, isPercent: false}
    : {kind: "temporal", temporalKind: seedSource.temporalKind}};
}
