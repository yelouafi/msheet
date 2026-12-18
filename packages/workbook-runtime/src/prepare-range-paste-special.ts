import {normalizeBounds} from "@msheet/core/bounds";
import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import {axisSpans, AXIS_PASTE_EDGE_MESSAGE} from "./features/whole-axis-ranges";
import {prepareWholeAxisPaste, wholeAxisPasteGeometry, checkWholeAxisPivot} from "./prepare-whole-axis-paste";
import {capturedFormatSource} from "./features/captured-axis-formats";
import {OutlineTransferIdentityError} from "./features/whole-axis-outlines";
import {isPasteSpecialRange} from "./features/paste-special-geometry";
import {copyAxisMap} from "./features/copy-axis-map";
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
    if (sources.length > 1 && sources.some(source => source.axis)) return reject("Paste Special requires a single axis capture.");
    const source = sources.length === 1 ? sources[0] : undefined;
    const axis = source?.axis;
    if (axis && !command.options.transpose && !command.options.skipBlanks
      && (command.options.mode === "formats" || (command.options.mode === "values" || command.options.mode === "formula") && command.options.operation === "none")) {
      if (!isPasteSpecialRange(command.targetRange)) return reject("Invalid Paste Special destination.");
      const spans = axisSpans(axis), start = command.targetRange.start;
      if (spans.rows && start.row !== 0 || spans.cols && start.col !== 0)
        return {status: "rejected", code: "invalidRangePaste", message: AXIS_PASTE_EDGE_MESSAGE};
      if (command.options.mode === "formats" && sheet.protection)
        return {status: "rejected", code: "worksheetProtected", message: "Axis paste is unavailable on protected worksheets."};
      const from = source!.range;
      const laneSize = axis === "columns" ? from.end.col - from.start.col + 1 : from.end.row - from.start.row + 1;
      const selectedSize = axis === "columns" ? command.targetRange.end.col - start.col + 1 : command.targetRange.end.row - start.row + 1;
      // Match session workbook-paste-special.ts resolvePasteTarget: exact lane multiples tile; otherwise paste once.
      const count = axis !== "sheet" && selectedSize % laneSize === 0 ? selectedSize / laneSize : 1;
      let current = state, changed = false;
      const validationSteps: Immutable<ValidationStep>[] = [];
      for (let tile = 0; tile < count; tile++) {
        budget.charge("maxExpressionSteps", 1);
        const at = {row: start.row + (axis === "rows" ? tile * laneSize : 0), col: start.col + (axis === "columns" ? tile * laneSize : 0)};
        const target = current.document.sheets[sheet.id];
        const geometry = wholeAxisPasteGeometry(source!.sheet, target, axis, normalizeBounds(from), at);
        if (geometry.end.row >= MAX_ROWS || geometry.end.col >= MAX_COLS) return reject("Paste Special exceeds valid worksheet dimensions.");
        const targetRange = {start: at, end: geometry.end};
        if (command.options.mode === "formats") {
          const participant = prepareWholeAxisPaste(current, capturedFormatSource(source!), target, axis, source!.axisOutlines, normalizeBounds(from), at, budget);
          if (participant.refusal) return participant.refusal;
          const result = yield* planPasteSpecialFormats(current, sources, sheet.id, targetRange, {...command.options, mode: "formats"}, registry, limits, budget, participant);
          if (result.status === "rejected") return result;
          if (result.status === "prepared") {current = ownData(result.state); changed = true;}
          validationSteps.push(ownData({command, pasteTargets: []}));
          continue;
        }
        const refusal = checkWholeAxisPivot(current, sheet.id, {topLeft: at, bottomRight: geometry.end}, budget);
        if (refusal) return refusal;
        const prepared = preparePasteSpecialCells({sources, destination: target.cells, destinationAxes: target, target: {start: at, end: {row: at.row + from.end.row - from.start.row, col: at.col + from.end.col - from.start.col}},
          wholeAxis: {bounds: geometry.bounds, blankBounds: geometry.bounds, blankTarget: {topLeft: at, bottomRight: geometry.end}},
          options: {...command.options, mode: command.options.mode}, readDestinationValue: () => null}, budget);
        const denied = checkPasteSpecialContentOwnership({...target, calculated: current.calculation.cells[sheet.id] ?? null,
          generated: current.calculation.generated[sheet.id]}, prepared.affected, budget, {topLeft: at, bottomRight: geometry.end});
        if (denied) return denied;
        validationSteps.push(ownData({command, pasteTargets: prepared.affected}));
        const authored = !prepared.changes.length && geometry.end.row < target.gridRows && geometry.end.col < target.gridCols ? {status: "unchanged" as const}
          : yield* planAuthoredCellChanges(current, sheet.id, {...prepared, requiredRows: geometry.end.row + 1, requiredCols: geometry.end.col + 1}, registry, limits, budget, {placement: true});
        if (authored.status === "rejected") return authored;
        const tables = yield* planTableRangeEdits(authored.status === "prepared" ? ownData(authored.state) : current, sheet.id, prepared.affected, registry, limits, budget);
        if (tables.status === "rejected") return tables;
        const result = tables.status === "unchanged" ? authored : tables;
        if (result.status === "prepared") {current = ownData(result.state); changed = true;}
      }
      return {...(changed ? {status: "prepared" as const, state: current} : {status: "unchanged" as const}), validationSteps: ownData(validationSteps)};
    }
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
      const hiddenColumns = axis === "columns" || axis === "sheet" ? copyAxisMap(source!.sheet.hiddenColumns ?? {}, sheet.hiddenColumns ?? {},
        Math.max(sheet.gridCols, dimensions.requiredCols), source!.range.start.col, source!.range.end.col, command.targetRange.start.col, "column", "visibility", budget) : sheet.hiddenColumns;
      const visibilityChanged = !equalData(sheet.hiddenColumns ?? {}, hiddenColumns ?? {});
      const validationSteps = ownData([{command, pasteTargets: []}]);
      if (!visibilityChanged && dimensions.columnWidths === sheet.columnWidths && dimensions.requiredCols <= sheet.gridCols) return {status: "unchanged", validationSteps};
      const candidate = ownData({...state, document: {...state.document, sheets: {...state.document.sheets,
        [sheet.id]: {...sheet, columnWidths: dimensions.columnWidths, ...(hiddenColumns === undefined ? {} : {hiddenColumns})}}}});
      return {...(yield* planAuthoredCellChanges(candidate, sheet.id, {cells: sheet.cells, changes: [], requiredRows: sheet.gridRows,
        requiredCols: dimensions.requiredCols}, registry, limits, budget, {visibilityChanged})), validationSteps};
    }
    const prepared = preparePasteSpecialCells({sources, destination: sheet.cells, destinationAxes: sheet, target: command.targetRange, options: {...command.options, mode: command.options.mode},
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
    if (error instanceof OutlineTransferIdentityError) return {status: "rejected", code: "identityExhausted", message: error.message};
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError || error instanceof RangeError) return reject(error.message);
    throw error;
  }
}

export function prepareRangePasteSpecial(...args: Parameters<typeof planRangePasteSpecial>): Preparation<WorkbookState> & {readonly validationSteps?: readonly Immutable<ValidationStep>[]} {
  return runPivotCalculationPlan(planRangePasteSpecial(...args));
}
