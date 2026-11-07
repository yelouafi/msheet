import {readAuthoredFormat} from "./features/authored-format-base";
import {runPivotCalculationPlan} from "./internal/pivot-calculation-plan";
import type {CellRange} from "@msheet/core/types";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {WorkbookState, AuthoredCell, AuthoredConditionalFormatRule} from "./model/workbook";
import type {CapturedRangeCopySource} from "./range-copy-source";
import type {CalculationBudget, CalculationLimits} from "./model/calculation-limits";
import {ownData, type Immutable} from "./internal/owned-data";
import {readStoredCell} from "./internal/cell-store";
import {equalData} from "./internal/equal-data";
import {preparePasteSpecialCells, type PasteSpecialCellOptions} from "./features/paste-special-cells";
import {preparePasteSpecialTransfers} from "./features/paste-special-transfers";
import {preparePasteSpecialRules} from "./features/paste-special-rules";
import {preparePasteSpecialBorders} from "./features/paste-special-borders";
import {planAuthoredCellChanges} from "./prepare-authored-cell-changes";

export function* planPasteSpecialFormats(state: Immutable<WorkbookState>, sources: readonly CapturedRangeCopySource[], sheetId: string,
  target: Immutable<CellRange>, options: PasteSpecialCellOptions, registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits, budget: CalculationBudget) {
  const sheet = state.document.sheets[sheetId];
  const cells = preparePasteSpecialCells({sources, defaultTextColor: state.document.defaultTextColor, destination: sheet.cells, destinationAxes: sheet, target, options: {...options, mode: "formats"}, readDestinationValue: () => null}, budget);
  if (!cells.hasFormatTargets) return {status: "unchanged" as const, validationSteps: []};
  const transfers = preparePasteSpecialTransfers(sources, target, options, budget);
  const requiredRows = target.end.row + 1, requiredCols = target.end.col + 1;
  function* occupiedIds() {
    for (const key in state.document.sheets) if (Object.hasOwn(state.document.sheets, key)) {
      budget.charge("maxCellReads", 1);
      for (const rule of state.document.sheets[key].dataValidationRules ?? []) yield rule.id;
      for (const rule of state.document.sheets[key].conditionalFormats ?? []) yield rule.id;
    }
    for (const source of sources) {
      for (const rule of source.sheet.dataValidationRules ?? []) yield rule.id;
      for (const rule of source.sheet.conditionalFormats ?? []) yield rule.id;
    }
  }
  const rules = preparePasteSpecialRules("formats", sheet.conditionalFormats ?? [], {id: sheet.id, name: sheet.name,
    rows: Math.max(sheet.gridRows, requiredRows), cols: Math.max(sheet.gridCols, requiredCols)}, transfers, state.identities.nextRule, occupiedIds(), budget, registry);
  const rulesChanged = !equalData(sheet.conditionalFormats ?? [], rules.rules);
  const borders = preparePasteSpecialBorders(sheet.borderEdges, transfers, options.transpose, state.identities.nextBorderOrder, budget);
  if (!cells.changes.length && !rulesChanged && borders.edges === sheet.borderEdges && requiredRows <= sheet.gridRows && requiredCols <= sheet.gridCols)
    return {status: "unchanged" as const, validationSteps: []};
  if (sheet.protection) {
    const denied = () => ({status: "rejected" as const, code: "worksheetProtected", message: "Worksheet protection does not permit this format paste."});
    if (!sheet.protection.permissions.formatCells || rulesChanged) return denied();
    const afterSheet = {...sheet, cells: cells.cells};
    for (const {row, col} of cells.affected) {
      budget.charge("maxCellReads", 2);
      const before = readStoredCell<AuthoredCell>(sheet.cells, row, col), after = readStoredCell<AuthoredCell>(cells.cells, row, col);
      const oldFormat = readAuthoredFormat(sheet, row, col, before), newFormat = readAuthoredFormat(afterSheet, row, col, after);
      if (oldFormat?.locked !== newFormat?.locked || oldFormat?.hiddenFormula !== newFormat?.hiddenFormula) return denied();
    }
  }
  const candidate = ownData({...state, identities: {...state.identities, nextRule: rules.nextRule, nextBorderOrder: borders.nextOrder},
    document: {...state.document, sheets: {...state.document.sheets, [sheetId]: {...sheet, borderEdges: borders.edges,
      ...(rulesChanged ? {conditionalFormats: rules.rules as readonly Immutable<AuthoredConditionalFormatRule>[]} : {})}}}});
  return {...(yield* planAuthoredCellChanges(candidate, sheetId, {...cells, requiredRows, requiredCols, tableOverrideChanges: []}, registry, limits, budget)), validationSteps: []};
}

export function preparePasteSpecialFormats(...args: Parameters<typeof planPasteSpecialFormats>) {
  return runPivotCalculationPlan(planPasteSpecialFormats(...args));
}
