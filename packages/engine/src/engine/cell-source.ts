import type { CellData, CellSource } from "./core/types";
import { resolveFormulaLocale } from "./formula/formula-locale";
import { isFormulaInput, localizeFormulaInput } from "./formula/input";
import { getLocalizedBooleanLiteral } from "./formula/localization";
import {
  formatNumericForDisplay,
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
  type NumericValue,
} from "./numeric";
import { normalizeLocaleSetting } from "./settings";
import { formatTemporalInput, type DateOrderPreference } from "./temporal";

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
  cell: Pick<CellData, "input" | "value" | "source">,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  functionLanguage?: string,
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
): void {
  cell.input = buildCommittedCellInput(
    cell,
    locale,
    dateOrderPreference,
    decimalSeparator,
    functionLanguage,
  );
}

export function getLocalizedCellEditorInput(
  cell: CellData | undefined,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  functionLanguage?: string,
): string {
  if (!cell) return "";
  if (cell.source?.kind === "formula" || isFormulaInput(cell.input)) {
    return localizeFormulaInput(cell.input, { locale, decimalSeparator, functionLanguage });
  }
  return buildCommittedCellInput(cell, locale, dateOrderPreference, decimalSeparator, functionLanguage);
}
