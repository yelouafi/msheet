import {readEnvironmentNumeric} from "./formula-environment";
import {resolveCapturedRangeOrigin} from "./features/resolve-captured-range-origin";
import type {WorksheetCopyOrigins} from "./internal/worksheet-copy-origins";
import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import {planPasteSpecialFormats} from "./prepare-paste-special-formats";
import {preparePasteSpecialTransfers} from "./features/paste-special-transfers";
import {preparePasteSpecialRules} from "./features/paste-special-rules";
import {equalData} from "./internal/equal-data";
import type {AuthoredDataValidationRule} from "./model/workbook";
import {preparePasteSpecialColumnWidths} from "./features/paste-special-column-widths";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {SingleWorkbookCommand} from "./commands";
import type {Preparation} from "./internal/command-coordinator";
import {ownData, type Immutable} from "./internal/owned-data";
import {CalculationLimitError, type CalculationBudget, type CalculationLimits} from "./model/calculation-limits";
import type {ValidationStep} from "./model/validation-step";
import {storeValue} from "./model/value";
import type {WorkbookState} from "./model/workbook";
import {readRangeCopySource} from "./range-copy-source";
import {preparePasteSpecialCells} from "./features/paste-special-cells";
import {checkPasteSpecialContentOwnership} from "./features/paste-special-ownership";
import {readCandidateCell} from "./features/candidate-cell";
import {planAuthoredCellChanges} from "./prepare-authored-cell-changes";
import {planTableRangeEdits} from "./prepare-table-range-edits";

export function *planRangePasteSpecial(state: Immutable<WorkbookState>, command: Immutable<Extract<SingleWorkbookCommand, {kind: "range.pasteSpecial"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget, copyOrigins?: WorksheetCopyOrigins):
  PivotCalculationPlan<Preparation<WorkbookState> & {readonly validationSteps?: readonly Immutable<ValidationStep>[]}> {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidPasteSpecial", message});
  try {
    if (typeof command.targetSheetId !== "string" || !Object.hasOwn(state.document.sheets, command.targetSheetId))
      return reject("Paste Special requires an existing destination worksheet.");
    if (!Array.isArray(command.sources) || !command.sources.length || command.sources.length > 1024
      || !command.targetRange?.start || !command.targetRange.end || !command.options
      || command.options.mode !== "values" && command.options.mode !== "formula" && command.options.mode !== "column-width" && command.options.mode !== "validation" && command.options.mode !== "formats") return reject("Invalid Paste Special command.");
    if (!["none", "add", "subtract", "multiply", "divide"].includes(command.options.operation)
      || typeof command.options.skipBlanks !== "boolean" || typeof command.options.transpose !== "boolean") return reject("Invalid Paste Special options.");
    const sheet = state.document.sheets[command.targetSheetId];
    const sources = command.sources.map(source => {budget.charge("maxMaterializedCells", 1); return readRangeCopySource(resolveCapturedRangeOrigin(source, state.document.sheets, copyOrigins, budget));});
    if (command.options.mode === "formats") return (yield* planPasteSpecialFormats(state, sources, sheet.id, command.targetRange, {...command.options, mode: "formats"}, registry, limits, budget));
    if (command.options.mode === "validation") {
      const transfers = preparePasteSpecialTransfers(sources, command.targetRange, command.options, budget);
      if (!transfers.length) return {status: "unchanged", validationSteps: []};
      if (sheet.protection) return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit pasting validation rules."};
      const requiredRows = command.targetRange.end.row + 1, requiredCols = command.targetRange.end.col + 1;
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
      const rules = preparePasteSpecialRules("validation", sheet.dataValidationRules ?? [],
        {id: sheet.id, name: sheet.name, rows: Math.max(sheet.gridRows, requiredRows), cols: Math.max(sheet.gridCols, requiredCols)},
        transfers, state.identities.nextRule, occupiedIds(), budget, registry);
      if (equalData(rules.rules, sheet.dataValidationRules ?? []) && requiredRows <= sheet.gridRows && requiredCols <= sheet.gridCols)
        return {status: "unchanged", validationSteps: []};
      const candidate = ownData({...state, identities: {...state.identities, nextRule: rules.nextRule},
        document: {...state.document, sheets: {...state.document.sheets, [sheet.id]: {...sheet, dataValidationRules: rules.rules as readonly Immutable<AuthoredDataValidationRule>[]}}}});
      return {...(yield* planAuthoredCellChanges(candidate, sheet.id, {cells: sheet.cells, changes: [], requiredRows, requiredCols}, registry, limits, budget)), validationSteps: []};
    }
    if (command.options.mode === "column-width") {
      if (sheet.protection && !sheet.protection.permissions.formatColumns)
        return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit pasting column widths."};
      const dimensions = preparePasteSpecialColumnWidths(sources, sheet.columnWidths, sheet.gridCols, command.targetRange, budget);
      if (dimensions.columnWidths === sheet.columnWidths && dimensions.requiredCols <= sheet.gridCols) return {status: "unchanged", validationSteps: []};
      const candidate = ownData({...state, document: {...state.document, sheets: {...state.document.sheets,
        [sheet.id]: {...sheet, columnWidths: dimensions.columnWidths}}}});
      return {...(yield* planAuthoredCellChanges(candidate, sheet.id, {cells: sheet.cells, changes: [], requiredRows: sheet.gridRows,
        requiredCols: dimensions.requiredCols}, registry, limits, budget)), validationSteps: []};
    }
    const prepared = preparePasteSpecialCells({sources, settings: state.document.settings, numericBackend: readEnvironmentNumeric(registry), destination: sheet.cells, target: command.targetRange, options: {...command.options, mode: command.options.mode},
      readDestinationValue: (row, col) => storeValue(readCandidateCell({cells: sheet.cells, calculated: state.calculation.cells[sheet.id] ?? null,
        generated: state.calculation.generated[sheet.id]}, row, col, budget)?.value ?? null)}, budget);
    const denied = checkPasteSpecialContentOwnership({rowFormats: sheet.rowFormats, columnFormats: sheet.columnFormats, cells: sheet.cells, merges: sheet.merges, protection: sheet.protection,
      calculated: state.calculation.cells[sheet.id] ?? null, generated: state.calculation.generated[sheet.id]}, prepared.affected, budget);
    if (denied) return denied;
    const validationSteps = ownData([{command, pasteTargets: prepared.affected}]);
    if (!prepared.affected.length) return {status: "unchanged", validationSteps};
    const requiredRows = command.targetRange.end.row + 1, requiredCols = command.targetRange.end.col + 1;
    const authored = !prepared.changes.length && requiredRows <= sheet.gridRows && requiredCols <= sheet.gridCols
      ? {status: "unchanged" as const}
      : yield* planAuthoredCellChanges(state, sheet.id, {...prepared, requiredRows, requiredCols}, registry, limits, budget, {placement: true});
    if (authored.status === "rejected") return authored;
    const tables = yield* planTableRangeEdits(authored.status === "prepared" ? ownData(authored.state) : state,
      sheet.id, prepared.affected, registry, limits, budget);
    return {...(tables.status === "unchanged" ? authored : tables), validationSteps};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError || error instanceof RangeError) return reject(error.message);
    throw error;
  }
}

export function prepareRangePasteSpecial(...args: Parameters<typeof planRangePasteSpecial>): Preparation<WorkbookState> & {readonly validationSteps?: readonly Immutable<ValidationStep>[]} {
  return runPivotCalculationPlan(planRangePasteSpecial(...args));
}
