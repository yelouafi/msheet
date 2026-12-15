import {readEffectiveAuthoredFormat} from "./features/authored-format-base";
import type {CellCommentThread} from "@msheet/core/types";
import {createCopiedCommentIdentities} from "./features/copied-comment-identities";
import {readEnvironmentNumeric} from "./formula-environment";
import {isNumericValue} from "@msheet/core/numeric";
import {readCellEditorInput} from "./read-cell-editor-input";
import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import {prepareAutofillRangeGeometry} from "./features/autofill-range-geometry";
import {autofillRangeCells} from "./features/autofill-range-cells";
import {isCoordInBounds} from "@msheet/core/bounds";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {SingleWorkbookCommand} from "./commands";
import type {AuthoredCell, WorkbookState} from "./model/workbook";
import type {ValidationStep} from "./model/validation-step";
import type {Preparation} from "./internal/command-coordinator";
import {ownData, type Immutable} from "./internal/owned-data";
import {equalData} from "./internal/equal-data";
import {CalculationLimitError, type CalculationBudget, type CalculationLimits} from "./model/calculation-limits";
import {prepareFillRangeGeometry} from "./features/fill-range-geometry";
import {prepareCopyRangeSource} from "./features/copy-range-source";
import {planFillRangeCells} from "./features/fill-range-cells";
import {fillRangeBorders} from "./features/fill-range-borders";
import {fillRangeRules} from "./features/fill-range-rules";
import {validateFillRangeOwners} from "./features/fill-range-guards";
import {checkCopyRangeProtection} from "./features/copy-range-protection";
import {readCandidateCell} from "./features/candidate-cell";
import {planAuthoredCellChanges} from "./prepare-authored-cell-changes";
import {storedCells, storedCellsInRange} from "./internal/cell-store";
import {planTableRangeEdits} from "./prepare-table-range-edits";

export function *planRangeFill(state: Immutable<WorkbookState>, command: Immutable<Extract<SingleWorkbookCommand, {kind: "range.fill" | "range.autofill"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget):
  PivotCalculationPlan<Preparation<WorkbookState> & {readonly validationSteps?: readonly Immutable<ValidationStep>[]}> {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidRangeFill", message});
  if (typeof command.sheetId !== "string" || !Object.hasOwn(state.document.sheets, command.sheetId)) return reject("Fill requires an existing worksheet.");
  try {
    const options = command.kind === "range.autofill" ? {kind: "copy" as const, direction: "down" as const} : command.options;
    if (!options || options.kind !== "copy" && options.kind !== "series") return reject("Fill requires copy or series options.");
    if (options.kind === "series" && (!['number', 'date', 'weekday', 'month', 'text-number'].includes(options.seriesType)
      || typeof options.step !== "number" || options.stopValue !== undefined && typeof options.stopValue !== "number" && typeof options.stopValue !== "string"))
      return reject("Invalid fill series options.");
    const original = state.document.sheets[command.sheetId];
    const sheet = {...original, rows: original.gridRows, cols: original.gridCols,
      calculated: state.calculation.cells[original.id] ?? null, generated: state.calculation.generated[original.id]};
    const geometry = command.kind === "range.autofill" ? prepareAutofillRangeGeometry(command.source, command.target, sheet, budget)
      : prepareFillRangeGeometry(command.range, options.direction, sheet, budget);
    if (!geometry.target) return {status: "unchanged", validationSteps: []};
    if (options.kind === "series" && (!Number.isFinite(options.step) || options.step === 0
      || ["date", "weekday", "month"].includes(options.seriesType) && !Number.isSafeInteger(options.step)))
      return {status: "unchanged", validationSteps: []};
    const sourceCells = prepareCopyRangeSource(sheet, geometry.source, budget);
    const fill = options.kind === "copy" ? {kind: "copy" as const} : {kind: "series" as const, options,
      settings: state.document.settings, readSeed: (coord: {readonly row: number; readonly col: number}) => {
        const cell = readCandidateCell(sheet, coord.row, coord.col, budget), value = cell?.value;
        // Text-number series edits seed spelling, so captured numbers need
        // localized editor text rather than their canonical storage input.
        return {input: options.seriesType === "text-number" && cell && !cell.source && isNumericValue(value)
          ? readCellEditorInput({input: cell.input, value}, state.document.settings, registry, budget) : cell?.input ?? "",
          numericValue: isNumericValue(value) ? readEnvironmentNumeric(registry).toApproxNumber(value) : null,
          displayFormat: readEffectiveAuthoredFormat(sheet, coord.row, coord.col, cell)?.displayFormat};
      }};
    function* residentThreads() {
      for (const id of state.document.sheetOrder) {
        budget.charge("maxCellReads", 1);
        for (const [, , cell] of storedCells<AuthoredCell>(state.document.sheets[id].cells)) {
          budget.charge("maxCellReads", 1);
          if (cell.commentThread) yield cell.commentThread;
        }
      }
    }
    let rebaseComments: ReturnType<typeof createCopiedCommentIdentities> | undefined;
    const copyCommentThread = (thread: Immutable<CellCommentThread>) => {
      // All fill donors are resident; reserve once, only for actual copied threads.
      rebaseComments ??= createCopiedCommentIdentities(residentThreads(), [], budget);
      return rebaseComments(thread);
    };
    const cells = command.kind === "range.autofill" ? autofillRangeCells({...sheet, sourceCells}, geometry, state.document.settings, budget, readEnvironmentNumeric(registry), copyCommentThread)
      : yield* planFillRangeCells({...sheet, sourceCells}, command.range, options.direction, fill, budget, readEnvironmentNumeric(registry), copyCommentThread);
    const targets = cells.transferRanges;
    if (!targets.length) return {status: "unchanged", validationSteps: []};
    validateFillRangeOwners(sheet, geometry, targets, budget);
    const borders = fillRangeBorders(original.borderEdges, geometry, state.identities.nextBorderOrder, budget, coord => {
      for (const target of targets) {budget.charge("maxExpressionSteps", 1); if (isCoordInBounds(target, coord)) return true;}
      return false;
    });
    function* occupiedIds() {
      for (const id in state.document.sheets) if (Object.hasOwn(state.document.sheets, id)) {
        budget.charge("maxCellReads", 1);
        const source = state.document.sheets[id];
        for (const rule of source.dataValidationRules ?? []) yield rule.id;
        for (const rule of source.conditionalFormats ?? []) yield rule.id;
      }
    }
    const rules = fillRangeRules(sheet, geometry, targets, state.identities.nextRule, occupiedIds(), budget, registry);
    const rulesChanged = !equalData(original.dataValidationRules ?? [], rules.dataValidationRules)
      || !equalData(original.conditionalFormats ?? [], rules.conditionalFormats);
    const bordersChanged = borders.edges !== original.borderEdges;
    for (const bounds of targets) {
      const protection = checkCopyRangeProtection({...original, protection: original.protection, before: original.cells, after: cells.cells,
        bounds, rulesChanged, bordersChanged}, budget);
      if (protection) return {...protection, message: "Worksheet protection does not permit this fill."};
    }
    const validationSteps = ownData([{command, fillTargets: targets}]);
    const coords = new Map<string, {row: number; col: number}>();
    let hasTables = false;
    for (const table of Object.values(state.document.tables)) {
      budget.charge("maxCellReads", 1);
      if (table.sheetId === original.id) {hasTables = true; break;}
    }
    // Table inference needs unchanged authored targets and cleared cells only
    // when this worksheet owns tables. Avoid collecting unused coordinates.
    // Include them without walking
    // every empty grid cell in a large fill rectangle.
    if (hasTables) for (const target of targets) for (const source of [original.cells, cells.cells])
      for (const [row, col] of storedCellsInRange(source, target.topLeft.row, target.topLeft.col,
        target.bottomRight.row, target.bottomRight.col, () => budget.charge("maxCellReads", 1))) {
        const key = `${row}:${col}`;
        if (!coords.has(key)) {budget.charge("maxMaterializedCells", 1); coords.set(key, {row, col});}
      }
    const candidate = ownData({...state, identities: {...state.identities, nextRule: rules.nextRule, nextBorderOrder: borders.nextOrder},
      document: {...state.document, sheets: {...state.document.sheets, [original.id]: {...original, borderEdges: borders.edges,
        ...(rulesChanged ? {dataValidationRules: rules.dataValidationRules, conditionalFormats: rules.conditionalFormats} : {})}}}});
    const authored = !cells.changes.length && !rulesChanged && !bordersChanged ? {status: "unchanged" as const}
      : yield* planAuthoredCellChanges(candidate, original.id, {...cells, requiredRows: original.gridRows, requiredCols: original.gridCols}, registry, limits, budget, {placement: true});
    if (authored.status === "rejected") return authored;
    const orderedCoords = [...coords.values()].sort((a, b) => {
      budget.charge("maxExpressionSteps", 1);
      return geometry.axis === "row" ? a.col - b.col || a.row - b.row : a.row - b.row || a.col - b.col;
    });
    const tables = yield* planTableRangeEdits(authored.status === "prepared" ? ownData(authored.state) : state,
      original.id, orderedCoords, registry, limits, budget);
    return {...(tables.status === "unchanged" ? authored : tables), validationSteps};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError || error instanceof RangeError) return reject(error.message);
    throw error;
  }
}

export function prepareRangeFill(...args: Parameters<typeof planRangeFill>): Preparation<WorkbookState> & {readonly validationSteps?: readonly Immutable<ValidationStep>[]} {
  return runPivotCalculationPlan(planRangeFill(...args));
}
