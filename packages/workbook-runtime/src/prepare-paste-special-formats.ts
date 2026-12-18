import {prepareTableTotalOverrides} from "./features/table-total-overrides";
import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type {prepareWholeAxisPaste} from "./prepare-whole-axis-paste";
import {prepareCopyRangeBorders} from "./features/copy-range-borders";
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
  limits: CalculationLimits, budget: CalculationBudget, axisPaste?: ReturnType<typeof prepareWholeAxisPaste>) {
  const sheet = state.document.sheets[sheetId];
  const formatSources = axisPaste ? sources.map(source => ({...source, sheet: {...source.sheet, gridRows: Math.max(source.sheet.gridRows, axisPaste.rows), gridCols: Math.max(source.sheet.gridCols, axisPaste.cols)}, range: {start: axisPaste.bounds.topLeft, end: axisPaste.bounds.bottomRight}})) : sources;
  const cells = preparePasteSpecialCells({sources: formatSources, ...(axisPaste ? {wholeAxis: {bounds: axisPaste.bounds, ...axisPaste.axes}} : {}), defaultTextColor: state.document.defaultTextColor, destination: sheet.cells, oldDestinationAxes: sheet, destinationAxes: axisPaste?.sheet ?? sheet, target, options: {...options, mode: "formats"}, readDestinationValue: () => null}, budget);
  if (!axisPaste && !cells.hasFormatTargets) return {status: "unchanged" as const, validationSteps: []};
  const transfers = preparePasteSpecialTransfers(formatSources, target, options, budget);
  const ruleTransfers = axisPaste ? transfers.map(transfer => ({...transfer, source: {...transfer.source, sheet: {...transfer.source.sheet, gridRows: MAX_ROWS, gridCols: MAX_COLS}},
    range: {start: axisPaste.axes.blankBounds.topLeft, end: axisPaste.axes.blankBounds.bottomRight}})) : transfers;
  let requiredRows = target.end.row + 1, requiredCols = target.end.col + 1;
  if (axisPaste) for (const change of cells.changes) if (change.after.present) {
    requiredRows = Math.max(requiredRows, change.row + 1); requiredCols = Math.max(requiredCols, change.col + 1);
  }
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
    rows: axisPaste ? MAX_ROWS : Math.max(sheet.gridRows, requiredRows), cols: axisPaste ? MAX_COLS : Math.max(sheet.gridCols, requiredCols)}, ruleTransfers, state.identities.nextRule, occupiedIds(), budget, registry);
  const rulesChanged = !equalData(sheet.conditionalFormats ?? [], rules.rules);
  const borders = axisPaste ? prepareCopyRangeBorders({...sources[0].sheet, rows: axisPaste.rows, cols: axisPaste.cols, edges: sources[0].sheet.borderEdges},
    {...sheet, ...axisPaste.grid, edges: sheet.borderEdges}, axisPaste.bounds, target.start, state.identities.nextBorderOrder, budget)
    : preparePasteSpecialBorders(sheet.borderEdges, transfers, options.transpose, state.identities.nextBorderOrder, budget);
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
  if (!axisPaste?.changed && !cells.changes.length && !rulesChanged && borders.edges === sheet.borderEdges && requiredRows <= sheet.gridRows && requiredCols <= sheet.gridCols)
    return {status: "unchanged" as const, validationSteps: []};
  const tables = prepareTableTotalOverrides(state.document.tables, sheetId, cells.changes, budget, true);
  const candidate = ownData({...axisPaste?.rowState ?? state, identities: {...state.identities, nextRule: rules.nextRule, nextBorderOrder: borders.nextOrder, nextObject: axisPaste?.nextObject ?? state.identities.nextObject},
    document: {...state.document, tables, sheets: {...state.document.sheets, [sheetId]: {...axisPaste?.sheet ?? sheet, borderEdges: borders.edges,
      ...(rulesChanged ? {conditionalFormats: rules.rules as readonly Immutable<AuthoredConditionalFormatRule>[]} : {})}}}});
  return {...(yield* planAuthoredCellChanges(candidate, sheetId, {...cells, requiredRows, requiredCols, tableOverrideChanges: []}, registry, limits, budget, {visibilityChanged: axisPaste?.visibilityChanged})), validationSteps: []};
}

export function preparePasteSpecialFormats(...args: Parameters<typeof planPasteSpecialFormats>) {
  return runPivotCalculationPlan(planPasteSpecialFormats(...args));
}
