import type { CellData, CellSource } from "@msheet/core/types";
import type { DeepReadonly } from "@msheet/core/readonly";
import { resolveFormulaLocale } from "@msheet/formula/formula-locale";
import {
  isFormulaInput,
  localizeFormulaInput,
} from "./input";
import type { FormulaFunctionRegistryReadView } from "./function-registry";
import { getLocalizedBooleanLiteral } from "@msheet/formula/localization";
import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
  numericToCanonicalString,
  resolveNumericSeparators,
  type NumericValue,
} from "@msheet/core/numeric";
import { reconstructStoredTemporalInput, type DateOrderPreference } from "@msheet/core/temporal";

function normalizeLocaleSetting(value: string | undefined): string {
  const fallback = new Intl.DateTimeFormat().resolvedOptions().locale;
  const normalized = (value ?? fallback).replace(/[\r\n]/g, "").trim();
  return normalized || fallback;
}

function buildLocalizedNumericInput(
  value: NumericValue,
  source: Extract<CellSource, { kind: "number" }>,
  locale?: string,
  decimalSeparator = "",
): string {
  const separator = resolveNumericSeparators({locale, decimalSeparator}).decimalSeparator;
  if (!source.isPercent && source.fractionDigits <= 0) {
    return numericToCanonicalString(value).replace(".", separator);
  }

  // Edit precision comes from the authored source, independently of display
  // placeholders. Keep the original sign even if fixed-point rounding is zero.
  const raw = numericToApproxNumber(value) * (source.isPercent ? 100 : 1);
  if (!Number.isFinite(raw)) return numericToCanonicalString(value).replace(".", separator);
  // At these magnitudes percent products have no fractional part; fixed-point
  // rounding would overflow its decimal shift. Use canonical scientific text.
  if (source.isPercent && Math.abs(raw) >= 1e21) {
    return numericToCanonicalString(numberBackend.fromNumber(raw)).replace(".", separator) + "%";
  }
  const rounded = numberBackend.round(numberBackend.fromNumber(Math.abs(raw)), source.fractionDigits);
  const magnitude = numericToApproxNumber(rounded);
  const fixed = source.fractionDigits > 0
    ? magnitude.toFixed(source.fractionDigits) : String(Math.trunc(magnitude));
  return `${raw < 0 ? "-" : ""}${fixed.replace(".", separator)}${source.isPercent ? "%" : ""}`;
}

export function buildCommittedCellInput(
  cell: DeepReadonly<Pick<CellData, "input" | "value" | "source">>,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  functionLanguage?: string,
  _functionRegistry?: FormulaFunctionRegistryReadView,
): string {
  const source = cell.source;
  if (!source) return cell.input;

  switch (source.kind) {
    case "formula":
    case "text":
      return cell.input;
    case "boolean":
      return typeof cell.value === "boolean"
        ? getLocalizedBooleanLiteral(
            cell.value,
            resolveFormulaLocale({
              locale: normalizeLocaleSetting(locale),
              functionLanguage,
            }),
          )
        : cell.input;
    case "number":
      return isNumericValue(cell.value)
        ? buildLocalizedNumericInput(cell.value, source, locale, decimalSeparator)
        : cell.input;
    case "temporal":
      return isNumericValue(cell.value)
        ? reconstructStoredTemporalInput(
            cell.value.value, source.temporalKind, locale, dateOrderPreference, decimalSeparator, cell.input,
          ).input
        : cell.input;
  }
}

export function refreshCommittedCellInput(
  cell: CellData,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  functionLanguage?: string,
  functionRegistry?: FormulaFunctionRegistryReadView,
): void {
  cell.input = buildCommittedCellInput(
    cell,
    locale,
    dateOrderPreference,
    decimalSeparator,
    functionLanguage,
    functionRegistry,
  );
}

export function getLocalizedCellEditorInput(
  cell: DeepReadonly<CellData> | undefined,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  functionLanguage?: string,
  functionRegistry?: FormulaFunctionRegistryReadView,
): string {
  if (!cell) return "";
  if (cell.source?.kind === "formula" || isFormulaInput(cell.input)) {
    return localizeFormulaInput(cell.input, {
      locale,
      decimalSeparator,
      functionLanguage,
      functionRegistry,
    });
  }
  return buildCommittedCellInput(
    cell,
    locale,
    dateOrderPreference,
    decimalSeparator,
    functionLanguage,
    functionRegistry,
  );
}
