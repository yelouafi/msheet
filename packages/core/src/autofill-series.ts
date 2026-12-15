import {formatNumericForDisplay, numericToApproxNumber, parseNumericInputWithSeparators, type NumericBackend, type NumericValue} from "./numeric";
import {reconstructStoredTemporalInput, parseTemporalInput, type DateOrderPreference, type TemporalInputKind} from "./temporal";

const SERIES_EPSILON = 1e-9;

export type SeriesInputKind = "number" | TemporalInputKind;

export interface ParsedSeriesInput {
  kind: SeriesInputKind;
  value: NumericValue;
}

export function parseSeriesInput(
  input: string | undefined,
  numeric: NumericBackend,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
): ParsedSeriesInput | null {
  if (input === undefined) return null;
  const trimmed = input.trim();
  if (trimmed === "" || trimmed.startsWith("=") || trimmed.startsWith("+")) return null;

  const numericValue = parseNumericInputWithSeparators(trimmed, {
    locale,
    decimalSeparator,
    thousandsSeparator,
  });
  if (numericValue) {
    return {
      kind: "number",
      value: numericValue,
    };
  }

  const temporal = parseTemporalInput(trimmed, locale, dateOrderPreference, {grammar: "input", decimalSeparator});
  if (temporal) {
    return {
      kind: temporal.kind,
      value: numeric.fromNumber(temporal.serialNumber),
    };
  }

  return null;
}

export function isArithmeticSeries(
  values: NumericValue[],
  numeric: NumericBackend,
): boolean {
  if (values.length < 2) return false;
  const step = numeric.sub(values[1], values[0]);
  const stepNumber = numericToApproxNumber(step);
  for (let i = 2; i < values.length; i++) {
    const nextStep = numeric.sub(values[i], values[i - 1]);
    if (Math.abs(numericToApproxNumber(nextStep) - stepNumber) > SERIES_EPSILON) {
      return false;
    }
  }
  return true;
}

export function formatSeriesValue(
  value: NumericValue,
  numeric: NumericBackend,
  kind: SeriesInputKind,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
): string {
  if (kind !== "number") {
    return reconstructStoredTemporalInput(numericToApproxNumber(value), kind, locale, dateOrderPreference, decimalSeparator).input;
  }
  if (Math.abs(numericToApproxNumber(value)) < SERIES_EPSILON) {
    return formatNumericForDisplay(numeric.fromNumber(0), undefined, {
      locale,
      decimalSeparator,
      thousandsSeparator,
    });
  }
  return formatNumericForDisplay(value, undefined, {
    locale,
    decimalSeparator,
    thousandsSeparator,
  });
}
