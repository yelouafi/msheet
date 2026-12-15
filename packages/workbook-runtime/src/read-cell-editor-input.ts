import {readEnvironmentNumeric} from "./formula-environment";
import type {CellData, CellFormat} from "@msheet/core/types";
import {createCellDataFromInput, getLocalizedCellEditorInput, isFormulaInput, isTextInputDisplayFormat, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {Immutable} from "./internal/owned-data";
import type {WorkbookSettings} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";
import {numberBackend, isNumericValue, numericToCanonicalString, resolveNumericSeparators} from "@msheet/core/numeric";
import {getCellDisplayFormat, getCellTemporalKind, inferNumberInputScaleFromDisplayFormat} from "@msheet/formula/display-format";
import {formatTemporalInput} from "@msheet/core/temporal";
import {isError} from "@msheet/core/errors";

/** Native/imported literal records can predate quoted editor syntax. Preserve
 * their stored value when presenting input that will pass through auto parsing. */
export function readCellEditorInput(cell: CellData | undefined, settings: Immutable<WorkbookSettings>,
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget, authoredFormat?: Readonly<CellFormat>, generated = false) {
  budget.charge("maxExpressionSteps", cell?.input.length ?? 0);
  if (generated && typeof cell?.value === "string") {
    budget.charge("maxExpressionSteps", cell.value.length);
    return cell.value;
  }
  // Spill children have formula provenance, but no authored formula input of their own.
  if (cell?.spill?.kind === "child") {const {source: _source, ...derived} = cell; cell = derived;}
  // Numeric literals follow the current format, including inherited formats.
  // General number sources retain their authored precision spelling.
  // The captured value remains exact until the user commits an edit.
  if (cell && isNumericValue(cell.value) && cell.source?.kind !== "formula"
    && (cell.source?.kind !== "number" || getCellDisplayFormat(authoredFormat))) {
    const value = cell.value.value;
    let kind = getCellTemporalKind({value: cell.value, format: authoredFormat});
    const roundedSeconds = Math.round(value * 86400);
    if (kind === "date" && roundedSeconds % 86400 !== 0 || kind === "time" && roundedSeconds >= 86400) kind = "date-time";
    if (value < 0 || roundedSeconds >= 2958466 * 86400) kind = undefined;
    const percent = inferNumberInputScaleFromDisplayFormat(authoredFormat?.displayFormat, value) === 100 && Number.isFinite(value * 100);
    // Canonical rendering rounds the percent product to 15 significant digits, removing multiplication noise.
    const input = kind ? formatTemporalInput(value, kind, settings.locale, settings.dateOrderPreference)
      : numericToCanonicalString(percent ? numberBackend.fromNumber(value * 100) : cell.value)
        .replace(".", resolveNumericSeparators(settings).decimalSeparator) + (percent ? "%" : "");
    budget.charge("maxExpressionSteps", input.length); return input;
  }
  // Captured literals may have no authored parsing metadata.
  if (cell && !cell.source) {
    if (isError(cell.value)) return cell.value.toString();
    if (typeof cell.value === "boolean") cell = {...cell, source: {kind: "boolean"}};
    // Escape captured text only when typing it back would not yield the same text.
    if (typeof cell.value === "string") cell = {...cell, input: cell.value};
  }
  if (cell && cell.source?.kind !== "formula" && typeof cell.value === "string") {
    if (isTextInputDisplayFormat(authoredFormat?.displayFormat)) return cell.input;
    budget.charge("maxExpressionSteps", cell.value.length);
    if (cell.input.startsWith("'")) return cell.input.slice(1) === cell.value ? cell.input : `'${cell.value}`;
    if (isFormulaInput(cell.input)) return `'${cell.value}`;
    const parsed = createCellDataFromInput(cell.input, {...settings, format: authoredFormat, functionRegistry: registry, numericBackend: readEnvironmentNumeric(registry)});
    return parsed.source?.kind === "text" && parsed.value === cell.value ? cell.input : `'${cell.value}`;
  }
  return getLocalizedCellEditorInput(cell, settings.locale, settings.dateOrderPreference,
    settings.decimalSeparator, settings.functionLanguage, registry);
}
