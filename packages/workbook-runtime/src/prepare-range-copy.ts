import {applyWholeAxisOutlineUpdate, createOutlineTransferAllocator, prepareWholeAxisOutlines, OutlineTransferIdentityError} from "./features/whole-axis-outlines";
import {prepareWholeAxisMetadata} from "./features/whole-axis-metadata";
import {mapAutomaticRows} from "./automatic-row-heights";
import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import {axisSpans, AXIS_PASTE_EDGE_MESSAGE} from "./features/whole-axis-ranges";
import {prepareWholeAxisTransfer, isUnchangedWholeAxisCapture} from "./features/whole-axis-transfer";
import {capturedFormatSource} from "./features/captured-axis-formats";
import {resolveCapturedRangeOrigin} from "./features/resolve-captured-range-origin";
import type {WorksheetCopyOrigins} from "./internal/worksheet-copy-origins";
import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import {captureRangeCopySource, readRangeCopySource} from "./range-copy-source";
import {doBoundsIntersect, normalizeBounds, type RectBounds} from "@msheet/core/bounds";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {SingleWorkbookCommand} from "./commands";
import type {AuthoredCell, WorkbookState} from "./model/workbook";
import type {ValidationStep} from "./model/validation-step";
import type {Preparation} from "./internal/command-coordinator";
import {ownData, type Immutable} from "./internal/owned-data";
import {equalData} from "./internal/equal-data";
import {CalculationLimitError, type CalculationBudget, type CalculationLimits} from "./model/calculation-limits";
import {getCopyRangeGeometry} from "./features/copy-range-geometry";
import {validateCopyRangeOwners} from "./features/copy-range-guards";
import {checkCopyRangeProtection} from "./features/copy-range-protection";
import {prepareCopyRangeSource} from "./features/copy-range-source";
import {planCopyRangeCells} from "./features/copy-range-cells";
import {prepareCopyRangeComments} from "./features/copy-range-comments";
import {copyRangeRules} from "./features/copy-range-rules";
import {prepareCopyRangeBorders} from "./features/copy-range-borders";
import {planAuthoredCellChanges} from "./prepare-authored-cell-changes";
import {storedCells, storedCellsInRange} from "./internal/cell-store";
import {planTableRangeEdits} from "./prepare-table-range-edits";

export function *planRangeCopy(state: Immutable<WorkbookState>, command: Immutable<Extract<SingleWorkbookCommand, {kind: "range.copy" | "range.paste"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget,
  options: {readonly copyOrigins?: WorksheetCopyOrigins; readonly deferSettlement?: boolean; readonly destinationCoverage?: readonly Immutable<RectBounds>[]} = {}):
  PivotCalculationPlan<Preparation<WorkbookState> & {readonly validationSteps?: readonly Immutable<ValidationStep>[];
    readonly tableEditCoords?: readonly {readonly row: number; readonly col: number}[]}> {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidRangeCopy", message});
  const document = state.document;
  if (typeof command.targetSheetId !== "string" || !Object.hasOwn(document.sheets, command.targetSheetId))
    return reject("Range copy requires an existing destination worksheet.");
  try {
    if (command.kind === "range.copy" && (typeof command.sourceSheetId !== "string" || !Object.hasOwn(document.sheets, command.sourceSheetId)))
      return reject("Range copy requires an existing source worksheet.");
    const token = command.kind === "range.paste" ? resolveCapturedRangeOrigin(command.source, document.sheets, options.copyOrigins, budget) : undefined;
    const retained = token ? readRangeCopySource(token) : undefined;
    const sourceRange = retained ? retained.range : command.kind === "range.copy" ? command.sourceRange : undefined;
    if (!sourceRange?.start || !sourceRange.end || sourceRange.sheet !== undefined || !command.targetStart) return reject("Range copy requires local source and destination coordinates.");
    if (![sourceRange.start.row, sourceRange.start.col, sourceRange.end.row, sourceRange.end.col]
      .every(value => Number.isSafeInteger(value) && value >= 0)) return reject("Range copy requires integer source coordinates.");
    const original = retained ? capturedFormatSource(retained) : document.sheets[command.kind === "range.copy" ? command.sourceSheetId : ""];
    const target = document.sheets[command.targetSheetId];
    let source = {...original, rows: original.gridRows, cols: original.gridCols};
    let bounds = normalizeBounds(sourceRange);
    const start = command.targetStart, axis = retained?.axis, spans = axisSpans(axis);
    if (![start.row, start.col].every(value => Number.isSafeInteger(value) && value >= 0)) return reject("Range copy requires integer destination coordinates.");
    if (axis && (spans.rows && start.row !== 0
      || spans.cols && start.col !== 0))
      return {status: "rejected", code: "invalidRangePaste", message: AXIS_PASTE_EDGE_MESSAGE};
    if (axis && target.protection) return {status: "rejected", code: "worksheetProtected", message: "Axis paste is unavailable on protected worksheets."};
    const axes = axis ? prepareWholeAxisTransfer(source, target, axis, bounds, start, budget) : undefined;
    if (axis) {
      const rows = spans.rows ? Math.max(source.rows, target.gridRows) : source.rows;
      const cols = spans.cols ? Math.max(source.cols, target.gridCols) : source.cols;
      source = {...source, rows, cols};
      bounds = {...bounds, bottomRight: {row: spans.rows ? rows - 1 : bounds.bottomRight.row,
        col: spans.cols ? cols - 1 : bounds.bottomRight.col}};
    }
    let requiredRows = start.row + (bounds.bottomRight.row - bounds.topLeft.row + 1);
    let requiredCols = start.col + (bounds.bottomRight.col - bounds.topLeft.col + 1);
    if (![requiredRows, requiredCols].every(value => Number.isSafeInteger(value) && value > 0 && value < Number.MAX_SAFE_INTEGER))
      return reject("Range copy exceeds valid worksheet dimensions.");
    const destination = {...target, ...(axes ? {rowFormats: axes.rowFormats, columnFormats: axes.columnFormats} : {}), rows: Math.max(target.gridRows, requiredRows), cols: Math.max(target.gridCols, requiredCols)};
    const {end} = getCopyRangeGeometry(source, destination, bounds, start);
    const footprint = {topLeft: start, bottomRight: end};
    if (axis) for (const region of state.calculation.generated[target.id]?.regions ?? []) {
      budget.charge("maxExpressionSteps", 1);
      if (doBoundsIntersect(footprint, normalizeBounds(region.range)))
        return {status: "rejected", code: "pivotResultCell", message: "Axis paste intersects a generated Pivot result."};
    }
    validateCopyRangeOwners(source, {...destination, calculated: state.calculation.cells[target.id] ?? null,
      generated: state.calculation.generated[target.id]}, bounds, start, budget, options.destinationCoverage);
    if (command.kind === "range.copy" && source.id === target.id && equalData(bounds.topLeft, start)) {
      const denied = checkCopyRangeProtection({...target, before: target.cells, after: target.cells,
        bounds, rulesChanged: false, bordersChanged: false}, budget);
      return denied ?? {status: "unchanged"};
    }
    if (axis && retained && source.id === target.id && equalData(bounds.topLeft, start)
      && equalData(destination.rowFormats, target.rowFormats) && equalData(destination.columnFormats, target.columnFormats)
      && equalData(retained.colorContext?.defaultTextColor ?? "#000000", document.defaultTextColor ?? "#000000")
      && isUnchangedWholeAxisCapture(token!, options.copyOrigins?.get(target.id),
        range => captureRangeCopySource(state, target.id, range, budget), budget)) return {status: "unchanged"};
    const captured = retained ? source.cells : prepareCopyRangeSource({...source, calculated: state.calculation.cells[source.id] ?? null,
      generated: state.calculation.generated[source.id]}, bounds, budget);
    function* residentThreads() {
      for (const id of document.sheetOrder) {
        budget.charge("maxCellReads", 1);
        for (const [, , cell] of storedCells<AuthoredCell>(document.sheets[id].cells)) {
          budget.charge("maxCellReads", 1);
          if (cell.commentThread) yield cell.commentThread;
        }
      }
    }
    const comments = prepareCopyRangeComments(captured, bounds, residentThreads(), budget);
    const cells = yield* planCopyRangeCells({...source, cells: comments, formulaHyperlinkCells: retained?.colorContext?.formulaHyperlinkCells, defaultTextColor: retained ? retained.colorContext?.defaultTextColor : document.defaultTextColor},
      {...destination, defaultTextColor: document.defaultTextColor}, bounds, start, budget, axes);
    if (axis) {
      for (const change of cells.changes) if (change.after.present) {
        requiredRows = Math.max(requiredRows, change.row + 1); requiredCols = Math.max(requiredCols, change.col + 1);
      }
    }
    const borders = prepareCopyRangeBorders({...source, edges: source.borderEdges}, {...destination, edges: destination.borderEdges}, bounds, start, state.identities.nextBorderOrder, budget);
    const borderEdges = borders.edges;
    function* occupiedIds() {
      if (retained) {
        for (const rule of source.dataValidationRules ?? []) yield rule.id;
        for (const rule of source.conditionalFormats ?? []) yield rule.id;
      }
      for (const id in document.sheets) if (Object.hasOwn(document.sheets, id)) {
        budget.charge("maxCellReads", 1);
        const sheet = document.sheets[id];
        for (const rule of sheet.dataValidationRules ?? []) yield rule.id;
        for (const rule of sheet.conditionalFormats ?? []) yield rule.id;
      }
    }
    const ruleBounds = {topLeft: bounds.topLeft, bottomRight: {
      row: spans.rows ? MAX_ROWS - 1 : bounds.bottomRight.row,
      col: spans.cols ? MAX_COLS - 1 : bounds.bottomRight.col}};
    const rules = copyRangeRules({...source, rows: MAX_ROWS, cols: MAX_COLS},
      {...destination, rows: MAX_ROWS, cols: MAX_COLS}, ruleBounds, start, state.identities.nextRule, occupiedIds(), budget,
      {skipOccupiedIds: retained !== undefined, deferFormulaProjection: options.deferSettlement}, registry);
    const metadata = axis ? prepareWholeAxisMetadata(source, target, axis, bounds, start, destination, budget) : {};
    const outlineIds = axis ? createOutlineTransferAllocator(document.sheets, state.identities.nextObject, budget) : undefined;
    const outlines = axis ? prepareWholeAxisOutlines(target, retained?.axisOutlines, axis, bounds, start, destination, outlineIds!, budget).targetGroups : {};
    const transferred = {...metadata, ...outlines};
    const visibilityChanged = !equalData(target.hiddenRows, {...target, ...metadata}.hiddenRows)
      || !equalData(target.rowGroups, {...target, ...outlines}.rowGroups);
    const rulesChanged = !equalData(target.dataValidationRules ?? [], rules.dataValidationRules)
      || !equalData(target.conditionalFormats ?? [], rules.conditionalFormats);
    const automaticRowsChanged = axis && axis !== "columns" && (state.automaticRows ?? []).some(row =>
      row.sheetId === target.id && row.row >= start.row && row.row <= (axis === "sheet" ? destination.rows - 1 : end.row));
    const metadataChanged = automaticRowsChanged || rulesChanged || borderEdges !== target.borderEdges
      || Object.entries(transferred).some(([key, value]) => !equalData(target[key as keyof typeof transferred], value))
      || Math.max(target.gridRows, requiredRows) !== target.gridRows || Math.max(target.gridCols, requiredCols) !== target.gridCols
      || !!axes && (!equalData(target.rowFormats, axes.rowFormats) || !equalData(target.columnFormats, axes.columnFormats));
    const protection = checkCopyRangeProtection({...target, protection: target.protection, before: target.cells, after: cells.cells,
      bounds: {topLeft: start, bottomRight: end}, rulesChanged, bordersChanged: borderEdges !== target.borderEdges}, budget);
    if (protection) return protection;
    const validationSteps = ownData([{command, ...(axis ? {copyTargets: [{topLeft: start, bottomRight: {
      row: spans.rows ? requiredRows - 1 : end.row,
      col: spans.cols ? requiredCols - 1 : end.col}}]} : {})}]);
    const coords = new Map<string, {row: number; col: number}>();
    for (const store of [target.cells, cells.cells]) for (const [row, col] of storedCellsInRange(store,
      start.row, start.col, Math.max(end.row, spans.rows ? requiredRows - 1 : end.row),
      Math.max(end.col, spans.cols ? requiredCols - 1 : end.col), () => budget.charge("maxCellReads", 1))) {
      const key = `${row}:${col}`;
      if (!coords.has(key)) {budget.charge("maxMaterializedCells", 1); coords.set(key, {row, col});}
    }
    const tableEditCoords = [...coords.values()].sort((a, b) => {
      budget.charge("maxExpressionSteps", 1); return a.row - b.row || a.col - b.col;
    });
    const {rowFormats: _rows, columnFormats: _cols, ...targetWithoutAxes} = target;
    const axisSheet = axes ? {...targetWithoutAxes, ...(axes.rowFormats ? {rowFormats: axes.rowFormats} : {}),
      ...(axes.columnFormats ? {columnFormats: axes.columnFormats} : {})} : target;
    const rowState = axis && axis !== "columns" ? mapAutomaticRows(state, budget, row =>
      row.sheetId === target.id && row.row >= start.row && row.row <= (axis === "sheet" ? destination.rows - 1 : end.row) ? null : row) : state;
    const candidate = ownData({...rowState, identities: {...state.identities, nextRule: rules.nextRule, nextBorderOrder: borders.nextOrder, nextObject: outlineIds?.nextObject ?? state.identities.nextObject}, document: {...document,
      sheets: {...document.sheets, [target.id]: {...applyWholeAxisOutlineUpdate(axisSheet, outlines), ...metadata, borderEdges,
        ...(rulesChanged ? {dataValidationRules: rules.dataValidationRules, conditionalFormats: rules.conditionalFormats} : {})}}}});
    // Multi-region ownership keeps this state private and settles every authored
    // write together. In particular, a header rename must see later regions'
    // final formulas, rather than rewriting an intermediate workbook.
    // pasteRegions is the sole deferred caller and rejects axis tokens before
    // reaching here; its finite geometry cannot grow from axis partitions.
    if (options.deferSettlement && axis) throw new TypeError("Axis captures cannot defer settlement.");
    if (options.deferSettlement) return {...(!cells.changes.length && !metadataChanged ? {status: "unchanged" as const}
      : {status: "prepared" as const, state: ownData({...candidate, document: {...candidate.document,
        sheets: {...candidate.document.sheets, [target.id]: {...candidate.document.sheets[target.id],
          cells: cells.cells, gridRows: destination.rows, gridCols: destination.cols}}}})}),
      validationSteps, tableEditCoords: ownData(tableEditCoords)};
    let prepared: Preparation<WorkbookState> = !cells.changes.length && !metadataChanged ? {status: "unchanged"}
      : yield* planAuthoredCellChanges(candidate, target.id, {...cells, requiredRows, requiredCols}, registry, limits, budget, {placement: true, visibilityChanged});
    if (prepared.status === "unchanged" && metadataChanged)
      prepared = (yield* planAuthoredCellChanges(candidate, target.id, {cells: target.cells, changes: [], requiredRows, requiredCols}, registry, limits, budget, {visibilityChanged}));
    if (prepared.status === "rejected") return prepared;
    const tables = yield* planTableRangeEdits(prepared.status === "prepared" ? ownData(prepared.state) : state,
      target.id, tableEditCoords, registry, limits, budget);
    return {...(tables.status === "unchanged" ? prepared : tables), validationSteps};
  } catch (error) {
    if (error instanceof OutlineTransferIdentityError) return {status: "rejected", code: "identityExhausted", message: error.message};
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError || error instanceof RangeError) return reject(error.message);
    throw error;
  }
}

export function prepareRangeCopy(...args: Parameters<typeof planRangeCopy>): Preparation<WorkbookState> & {readonly validationSteps?: readonly Immutable<ValidationStep>[]} {
  return runPivotCalculationPlan(planRangeCopy(...args));
}
