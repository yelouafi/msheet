import {readEnvironmentNumeric} from "./formula-environment";
import type {CellData} from "@msheet/core/types";
import {createCellDataFromInput, getLocalizedCellEditorInput, isFormulaInput, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {Immutable} from "./internal/owned-data";
import type {WorkbookSettings} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";

/** Native/imported literal records can predate quoted editor syntax. Preserve
 * their stored value when presenting input that will pass through auto parsing. */
export function readCellEditorInput(cell: CellData | undefined, settings: Immutable<WorkbookSettings>,
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget) {
  budget.charge("maxExpressionSteps", cell?.input.length ?? 0);
  if (cell && cell.source?.kind !== "formula" && typeof cell.value === "string") {
    budget.charge("maxExpressionSteps", cell.value.length);
    if (cell.input.startsWith("'")) return cell.input.slice(1) === cell.value ? cell.input : `'${cell.value}`;
    if (isFormulaInput(cell.input)) return `'${cell.value}`;
    const parsed = createCellDataFromInput(cell.input, {...settings, functionRegistry: registry, numericBackend: readEnvironmentNumeric(registry)});
    return parsed.source?.kind === "text" && parsed.value === cell.value ? cell.input : `'${cell.value}`;
  }
  return getLocalizedCellEditorInput(cell, settings.locale, settings.dateOrderPreference,
    settings.decimalSeparator, settings.functionLanguage, registry);
}
