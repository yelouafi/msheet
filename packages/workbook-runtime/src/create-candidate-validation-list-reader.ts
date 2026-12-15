import { formatCellDisplayValue } from "@msheet/formula/display-format";
import type { DataValidationListSource } from "@msheet/core/types";
import { resolveValidationList, type ValidationListQueries } from "./features/data-validation-list";
import { resolveStoredName } from "./features/names";
import { readCandidateDomainCell } from "./features/candidate-cell";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import type { WorkbookState } from "./model/workbook";

/** Root-only composition: features receive display/range queries, never the
 * workbook aggregate. This closure remains bound to one settled candidate. */
export function createCandidateValidationListReader(input: Immutable<WorkbookState>, sheetId: string, budget: CalculationBudget,
  resolveFormulaName?: (name: string, formula?: string) => ReturnType<ValidationListQueries["resolveName"]>,
  boundName?: {readonly name: string; readonly formula: string},
  resolveReference?: (formula: string) => ReturnType<ValidationListQueries["resolveName"]>) {
  const state = ownData(input), {sheets, namedRanges, settings} = state.document;
  const binding = boundName === undefined ? undefined : ownData(boundName);
  if (!Object.hasOwn(sheets, sheetId)) throw new TypeError("Missing validation worksheet.");
  return (source: Immutable<DataValidationListSource>) => resolveValidationList(source, settings.locale, {
    resolveReference: formula => resolveReference?.(formula) ?? {error: "unresolved"},
    resolveName(name) {
      budget.charge("maxCellReads", name.length + 1);
      // An explicit historical reference must resolve before owner-relative
      // lookup, which may now select a different local or workbook name.
      if (binding?.name === name) return resolveFormulaName?.(name, binding.formula) ?? {error: "unresolved"};
      const target = resolveStoredName(namedRanges, name, sheetId, undefined, () => undefined, settings.workbookName);
      if (!target) return {error: "missingNamedRange"};
      if (target.referenceError) return {error: "deletedRange"};
      // The root binds formula-name resolution to this validation coordinate.
      // A name's base cell is never substituted for its reference result.
      if (target.refersTo !== undefined) return resolveFormulaName?.(name) ?? {error: "unresolved"};
      return {sheetId: target.sheetId, range: {start: target.start, end: target.end}};
    },
    sheetSize(id) {
      budget.charge("maxCellReads", 1);
      return Object.hasOwn(sheets, id) ? {rows: sheets[id].gridRows, cols: sheets[id].gridCols} : undefined;
    },
    readDisplayValue(id, row, col) {
      const cell = readCandidateDomainCell({cells: sheets[id].cells, calculated: state.calculation.cells[id] ?? null,
        generated: state.calculation.generated[id]}, row, col, budget);
      return formatCellDisplayValue(cell, settings.locale, settings.dateOrderPreference,
        settings.decimalSeparator, settings.thousandsSeparator, settings.functionLanguage);
    },
  }, budget);
}
