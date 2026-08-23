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
  formatNumericForDisplay,
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
  type NumericValue,
} from "@msheet/core/numeric";
import { formatTemporalInput, type DateOrderPreference } from "@msheet/core/temporal";

function normalizeLocaleSetting(value: string | undefined): string {
  const fallback = new Intl.DateTimeFormat().resolvedOptions().locale;
  const normalized = (value ?? fallback).replace(/[\r\n]/g, "").trim();
  return normalized || fallback;
}

function buildNumericPattern(fractionDigits: number): string | undefined {
  if (fractionDigits <= 0) return undefined;
  return `0.${"0".repeat(fractionDigits)}`;
}

function buildLocalizedNumericInput(
  value: NumericValue,
  source: Extract<CellSource, { kind: "number" }>,
  locale?: string,
  decimalSeparator = "",
): string {
  const pattern = buildNumericPattern(source.fractionDigits);

  if (source.isPercent) {
    const percentValue = numberBackend.fromNumber(numericToApproxNumber(value) * 100);
    const base = formatNumericForDisplay(percentValue, pattern ?? "0", {
      locale,
      decimalSeparator,
      thousandsSeparator: "",
    });
    return `${base}%`;
  }

  return formatNumericForDisplay(value, pattern, {
    locale,
    decimalSeparator,
    thousandsSeparator: "",
  });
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
        ? formatTemporalInput(
            cell.value.value,
            source.temporalKind,
            locale,
            dateOrderPreference,
          )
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
