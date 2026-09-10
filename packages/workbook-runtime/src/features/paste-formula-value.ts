import {numericToCanonicalString, type NumericBackend} from "@msheet/core/numeric";
import {formatCellDisplayValue} from "@msheet/formula/display-format";
import {buildCommittedCellInput, createCellDataFromInput} from "@msheet/formula-language";
import type {Immutable} from "../internal/owned-data";
import type {AuthoredCell, CellContent, WorkbookSettings} from "../model/workbook";
import {storeValue, type StoredValue} from "../model/value";
import type {CalculationBudget} from "../model/calculation-limits";

/** Freeze a formula's displayed numeric/boolean result using destination locale.
 * Custom formats that cannot be parsed fall back to the captured typed value. */
export function pasteFormulaValue(cell: Immutable<AuthoredCell>, stored: Immutable<StoredValue>,
  settings: Immutable<Partial<WorkbookSettings>>, budget: CalculationBudget, numericBackend?: NumericBackend): Immutable<CellContent> {
  const value = stored;
  if (value === null || typeof value === "string" || typeof value === "object" && value.kind !== "number") {
    return {kind: "literal", input: value === null ? "" : typeof value === "string" ? value : value.type, value: stored};
  }
  const display = formatCellDisplayValue({input: cell.content.kind === "formula" ? cell.content.formula : cell.content.input, value, format: cell.format},
    settings.locale, settings.dateOrderPreference, settings.decimalSeparator, settings.thousandsSeparator, settings.functionLanguage);
  budget.charge("maxExpressionSteps", display.length);
  const probe = createCellDataFromInput(display, {...settings, numericBackend});
  let parsed = probe;
  if (!probe.source || probe.source.kind === "text") {
    const canonical = typeof value === "boolean" ? (value ? "TRUE" : "FALSE") : numericToCanonicalString(value);
    const source = createCellDataFromInput(canonical, {decimalSeparator: ".", thousandsSeparator: ""}).source;
    const input = buildCommittedCellInput({input: display, value, source}, settings.locale, settings.dateOrderPreference, settings.decimalSeparator, settings.functionLanguage);
    budget.charge("maxExpressionSteps", input.length);
    parsed = createCellDataFromInput(input, {...settings, numericBackend});
  }
  return {kind: "literal", input: parsed.input, value: storeValue(parsed.value), ...(parsed.source && parsed.source.kind !== "formula" ? {source: parsed.source} : {})};
}
