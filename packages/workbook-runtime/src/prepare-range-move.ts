import {prepareFilterRowMove, prepareTableFilterRowMove} from "./features/filter-snapshot-rows";
import {applyWholeAxisOutlineUpdate, captureAxisOutlines, createOutlineTransferAllocator, prepareWholeAxisOutlines, OutlineTransferIdentityError} from "./features/whole-axis-outlines";
import {captureAxisMetadata, prepareWholeAxisMetadata} from "./features/whole-axis-metadata";
import {mapAutomaticRows} from "./automatic-row-heights";
import {resolveWholeAxisRanges, axisSpans, AXIS_PASTE_EDGE_MESSAGE} from "./features/whole-axis-ranges";
import {prepareWholeAxisTransfer} from "./features/whole-axis-transfer";
import {captureAxisFormats, restoreAxisFormatCoordinates} from "./features/captured-axis-formats";
import type {ValidationStep} from "./model/validation-step";
import {RangeMoveReferenceError} from "./features/move-reference-error";
import type {ReferenceMoveDocumentFields} from "./reference-move-document-contract";
import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import {doBoundsIntersect, isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import {MAX_COLS, MAX_ROWS} from "@msheet/core/cell-address";
import type {CellCoord, CellRange} from "@msheet/core/types";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {WorkbookState} from "./model/workbook";
import type {Preparation} from "./internal/command-coordinator";
import {equalData} from "./internal/equal-data";
import {ownData, type Immutable} from "./internal/owned-data";
import {CalculationLimitError, type CalculationBudget, type CalculationLimits} from "./model/calculation-limits";
import {getCopyRangeGeometry} from "./features/copy-range-geometry";
import {validateMoveRangeOwners} from "./features/move-range-guards";
import {checkMoveRangeProtection} from "./features/move-range-protection";
import {planMoveRangeCells} from "./features/move-range-cells";
import {moveRangeBorders} from "./features/move-range-borders";
import {createMoveFormulaNameScope} from "./features/move-formula-name-scope";
import {prepareNameGridGrowth} from "./features/name-grid-growth";
import {moveDefinedNames} from "./features/move-defined-names";
import {moveChartReferences} from "./features/move-chart-references";
import {movePivotSources} from "./features/move-pivot-sources";
import {moveTableFormulas} from "./features/move-table-formulas";
import {RangeMoveRuleError} from "./features/preflight-move-rule-owner";
import {prepareMoveRuleCollections} from "./prepare-move-rule-collections";
import {planAuthoredWorkbookChanges} from "./prepare-authored-cell-changes";
import {storedCellsInRange} from "./internal/cell-store";
import {planTableRangeEdits} from "./prepare-table-range-edits";

/** Private range-move composition. Final refresh, input validation, history and
 * publication belong to the command coordinator. */
export function* planRangeMove(state: Immutable<WorkbookState>, command: {
  readonly sourceSheetId: string; readonly targetSheetId: string;
  readonly sourceRange: Immutable<CellRange>; readonly targetStart: Readonly<CellCoord>;
}, registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget): PivotCalculationPlan<Preparation<WorkbookState> & (
  {readonly status: "prepared"; readonly validationSteps: readonly Immutable<ValidationStep>[]} | {readonly status: "unchanged" | "rejected"})> {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidRangeMove", message});
  const document = state.document;
  if (typeof command.sourceSheetId !== "string" || typeof command.targetSheetId !== "string"
    || !Object.hasOwn(document.sheets, command.sourceSheetId) || !Object.hasOwn(document.sheets, command.targetSheetId))
    return reject("Range move requires existing source and destination worksheets.");
  try {
    const range = command.sourceRange, start = command.targetStart;
    if (!range?.start || !range.end || range.sheet !== undefined || !start)
      return reject("Range move requires local source and destination coordinates.");
    if (![range.start.row, range.start.col, range.end.row, range.end.col, start.row, start.col]
      .every(value => Number.isSafeInteger(value) && value >= 0)) return reject("Range move requires integer coordinates.");
    const source = document.sheets[command.sourceSheetId], target = document.sheets[command.targetSheetId];
    const resolved = resolveWholeAxisRanges([range], {rows: source.gridRows, cols: source.gridCols}, budget);
    const axis = resolved.wholeSheet ? "sheet" : resolved.wholeColumns.length === 1 ? "columns" : resolved.wholeRows.length === 1 ? "rows" : undefined;
    if (resolved.cellRanges.length !== 1 || resolved.wholeColumns.length > 1 || resolved.wholeRows.length > 1)
      throw new TypeError("Move requires one contiguous source range.");
    const spans = axisSpans(axis);
    if (axis && (spans.rows && start.row !== 0 || spans.cols && start.col !== 0)) return reject(AXIS_PASTE_EDGE_MESSAGE);
    let bounds = normalizeBounds(resolved.cellRanges[0]);
    if (source.id === target.id && bounds.topLeft.row === start.row && bounds.topLeft.col === start.col) return {status: "unchanged"};
    if (axis && (source.protection || target.protection))
      return {status: "rejected", code: "worksheetProtected", message: "Axis move is unavailable on protected worksheets."};
    const sourceRows = spans.rows ? Math.max(source.gridRows, target.gridRows) : source.gridRows;
    const sourceCols = spans.cols ? Math.max(source.gridCols, target.gridCols) : source.gridCols;
    bounds = {...bounds, bottomRight: {row: spans.rows ? sourceRows - 1 : bounds.bottomRight.row,
      col: spans.cols ? sourceCols - 1 : bounds.bottomRight.col}};
    const formulaBounds = {topLeft: bounds.topLeft, bottomRight: {
      row: spans.rows ? MAX_ROWS - 1 : bounds.bottomRight.row,
      col: spans.cols ? MAX_COLS - 1 : bounds.bottomRight.col}};
    const sourceFormatView = axis ? {...source, ...restoreAxisFormatCoordinates(captureAxisFormats(source,
      {start: formulaBounds.topLeft, end: formulaBounds.bottomRight}, budget), bounds.topLeft)} : source;
    // Both catalogs come from PRE. Remove first, then install the captured lanes.
    const removed = axis ? prepareWholeAxisTransfer({}, source, axis, bounds, bounds.topLeft, budget) : undefined;
    const axes = axis ? prepareWholeAxisTransfer(sourceFormatView, source.id === target.id ? removed! : target, axis, bounds, start, budget) : undefined;
    const rows = Math.max(target.gridRows, start.row + bounds.bottomRight.row - bounds.topLeft.row + 1);
    const cols = Math.max(target.gridCols, start.col + bounds.bottomRight.col - bounds.topLeft.col + 1);
    if (![rows, cols].every(value => Number.isSafeInteger(value) && value > 0 && value < Number.MAX_SAFE_INTEGER))
      return reject("Range move exceeds valid worksheet dimensions.");
    const sourceHost = {...source, rows: sourceRows, cols: sourceCols};
    const targetHost = {...target, rows, cols};
    const {end} = getCopyRangeGeometry(sourceHost, targetHost, bounds, start);
    const targetBounds = {topLeft: start, bottomRight: end};
    if (axis) for (const region of state.calculation.generated[target.id]?.regions ?? []) {
      budget.charge("maxExpressionSteps", 1);
      if (doBoundsIntersect(targetBounds, normalizeBounds(region.range)))
        return {status: "rejected", code: "pivotResultCell", message: "Axis move intersects a generated Pivot result."};
    }
    validateMoveRangeOwners({...sourceHost, calculated: state.calculation.cells[source.id] ?? null, generated: state.calculation.generated[source.id]},
      {...targetHost, calculated: state.calculation.cells[target.id] ?? null, generated: state.calculation.generated[target.id]}, bounds, start, budget, document.tables, axis === "rows");
    const withAxes = (sheet: typeof source, formats: NonNullable<typeof axes>) => {
      const {rowFormats: _rows, columnFormats: _cols, ...rest} = sheet;
      return {...rest, ...(formats.rowFormats ? {rowFormats: formats.rowFormats} : {}),
        ...(formats.columnFormats ? {columnFormats: formats.columnFormats} : {})};
    };
    const capturedMetadata = axis ? captureAxisMetadata(source, axis, bounds, state.automaticRows ?? [], source.id, budget) : {};
    const clippedBounds = {...bounds, bottomRight: {row: Math.min(bounds.bottomRight.row, source.gridRows - 1),
      col: Math.min(bounds.bottomRight.col, source.gridCols - 1)}};
    const removedMetadata = axis ? prepareWholeAxisMetadata({}, source, axis, clippedBounds, bounds.topLeft,
      {rows: source.gridRows, cols: source.gridCols}, budget) : {};
    const metadata = axis ? prepareWholeAxisMetadata(capturedMetadata, source.id === target.id ? {...target, ...removedMetadata} : target,
      axis, bounds, start, {rows, cols}, budget) : {};
    const outlineIds = axis ? createOutlineTransferAllocator(document.sheets, state.identities.nextObject, budget) : undefined;
    const outlines = axis ? prepareWholeAxisOutlines(target, captureAxisOutlines(source, axis, bounds, budget), axis,
      bounds, start, {rows, cols}, outlineIds!, budget, source) : undefined;
    const sheets = {...document.sheets};
    if (removed) sheets[source.id] = applyWholeAxisOutlineUpdate({...withAxes(source, removed), ...removedMetadata}, outlines?.sourceGroups ?? {});
    sheets[target.id] = applyWholeAxisOutlineUpdate({...(axes ? withAxes(sheets[target.id], axes) : target), ...metadata, gridRows: rows, gridCols: cols}, outlines?.targetGroups ?? {});
    if (axis === "rows") for (const id of new Set([source.id, target.id])) {
      const sheet = sheets[id];
      if (sheet.filters) sheets[id] = {...sheet, filters: prepareFilterRowMove(sheet.filters,
        bounds.topLeft.row, bounds.bottomRight.row, start.row, budget,
        source.id === target.id ? "sameSheet" : id === source.id ? "source" : "target")};
    }
    const rowState = axis && axis !== "columns" ? mapAutomaticRows(state, budget, row => {
      const resetSource = row.sheetId === source.id && row.row >= bounds.topLeft.row && row.row <= bounds.bottomRight.row;
      const writtenTarget = row.sheetId === target.id && row.row >= start.row && row.row <= (axis === "sheet" ? rows - 1 : end.row);
      return resetSource || writtenTarget ? null : row;
    }) : state;
    const hosts = document.sheetOrder.map(id => ({...sheets[id],
      rows: id === source.id ? Math.max(sheets[id].gridRows, sourceRows) : sheets[id].gridRows,
      cols: id === source.id ? Math.max(sheets[id].gridCols, sourceCols) : sheets[id].gridCols}));
    const nameScope = createMoveFormulaNameScope(Object.values(document.namedRanges), hosts, source.id, target.id, document.settings.workbookName, budget);
    const move = {bounds, start, nameScope, formulaBounds, sourceGeometry: {rows: sourceRows, cols: sourceCols}};
    const cells = yield* planMoveRangeCells(hosts, source.id, target.id, bounds, start, budget, nameScope, registry, formulaBounds, {sourceFormatView, destinationFormatView: sheets[target.id], ...axes});
    const changes = new Map(cells.map(change => [change.sheetId, change]));
    if (axis) {
      let requiredRows = rows, requiredCols = cols;
      for (const change of changes.get(target.id)?.changes ?? []) if (change.after.present) {
        requiredRows = Math.max(requiredRows, change.row + 1); requiredCols = Math.max(requiredCols, change.col + 1);
      }
      sheets[target.id] = {...sheets[target.id], gridRows: requiredRows, gridCols: requiredCols};
    }
    const borders = moveRangeBorders({...sourceHost, edges: source.borderEdges}, {...targetHost, edges: target.borderEdges},
      bounds, start, state.identities.nextBorderOrder, budget);
    const grownNames = prepareNameGridGrowth(document.namedRanges, document.sheets, sheets, budget);
    const grown = ownData({...rowState, document: {...document, sheets, namedRanges: grownNames}});
    const rules = prepareMoveRuleCollections(grown, move, budget, registry);
    const hasRules = (sheet: typeof source, footprint: typeof bounds) =>
      [...(sheet.dataValidationRules ?? []), ...(sheet.conditionalFormats ?? []).filter(rule => !rule.scope)]
        .some(rule => rule.ranges.some(range => doBoundsIntersect(footprint, normalizeBounds(range))));
    const sourceRules = hasRules(source, bounds);
    const denied = checkMoveRangeProtection({...source, protection: source.protection, before: source.cells,
      after: changes.get(source.id)?.cells ?? source.cells, bounds, rulesChanged: sourceRules, bordersChanged: borders.sourceEdges !== source.borderEdges},
      {...target, protection: target.protection, before: target.cells, after: changes.get(target.id)?.cells ?? target.cells,
        bounds: targetBounds, rulesChanged: sourceRules || hasRules(target, targetBounds), bordersChanged: borders.targetEdges !== target.borderEdges}, budget);
    if (denied) return denied;
    for (const collection of rules.collections) {
      const sheet = sheets[collection.sheetId];
      sheets[collection.sheetId] = {...sheet,
        ...(sheet.conditionalFormats === undefined && !collection.conditionalFormats.length ? {} : {conditionalFormats: collection.conditionalFormats}),
        ...(sheet.dataValidationRules === undefined && !collection.dataValidationRules.length ? {} : {dataValidationRules: collection.dataValidationRules})};
    }
    sheets[source.id] = {...sheets[source.id], borderEdges: borders.sourceEdges};
    sheets[target.id] = {...sheets[target.id], borderEdges: borders.targetEdges};
    const direct = {bounds: formulaBounds, start, sourceSheetId: source.id, targetSheetId: target.id, targetSheetName: target.name};
    const namedRanges = moveDefinedNames(grownNames, hosts, move, budget, registry);
    const sheetObjects = moveChartReferences(document.sheetObjects, direct, budget);
    const pivotSources = movePivotSources(document.pivotSources, direct, budget);
    const tables = {...document.tables};
    for (const id in tables) if (Object.hasOwn(tables, id)) {
      budget.charge("maxCellReads", 1);
      let table = tables[id];
      if (axis === "rows" && (table.sheetId === source.id || table.sheetId === target.id))
        table = prepareTableFilterRowMove(table, bounds.topLeft.row, bounds.bottomRight.row, start.row, budget,
          source.id === target.id ? "sameSheet" : table.sheetId === source.id ? "source" : "target");
      const host = sheets[table.sheetId];
      tables[id] = moveTableFormulas(table, host, {sourceSheetName: source.name, targetSheetName: target.name,
        sourceStart: formulaBounds.topLeft, sourceEnd: formulaBounds.bottomRight, targetStart: start}, changes.get(host.id)?.cells ?? host.cells, budget);
    }
    const movedDocument = {sheets, namedRanges, sheetObjects, pivotSources, tables} satisfies ReferenceMoveDocumentFields;
    const candidate = ownData({...rowState, identities: {...state.identities, nextRule: rules.nextRule, nextBorderOrder: borders.nextOrder, nextObject: outlineIds?.nextObject ?? state.identities.nextObject},
      document: {...document, ...movedDocument}});
    if (!cells.length && equalData(candidate.document, document) && equalData(candidate.identities, state.identities))
      return {status: "unchanged"};
    const prepared: Parameters<typeof planAuthoredWorkbookChanges>[1] = Object.fromEntries(cells.map(change =>
      [change.sheetId, {...change, tableOverrideChanges: change.sheetId === target.id
        ? change.changes.filter(cell => isCoordInBounds(targetBounds, cell)) : [], requiredRows: sheets[change.sheetId].gridRows, requiredCols: sheets[change.sheetId].gridCols}]));
    const validationSteps = ownData([{command: {kind: "range.move" as const, ...command}, moveTargets: {source: bounds, destination: targetBounds}}]);
    const visibilityChanged = !equalData(source.hiddenRows, sheets[source.id].hiddenRows)
      || !equalData(target.hiddenRows, sheets[target.id].hiddenRows)
      || !equalData(source.rowGroups, sheets[source.id].rowGroups) || !equalData(target.rowGroups, sheets[target.id].rowGroups);
    const authored = yield* planAuthoredWorkbookChanges(candidate, prepared, registry, limits, budget, {incremental: false, placement: true, visibilityChanged});
    if (authored.status !== "prepared") return authored;
    // Table expansion and inference cannot change a workbook with no tables.
    // Avoid scanning and sorting its entire destination after calculation.
    if (Object.keys(authored.state.document.tables).length === 0) return {...authored, validationSteps};
    const settled = ownData(authored.state), coords = new Map<string, {row: number; col: number}>();
    // Only the destination footprint is directly authored by the move. Reference
    // rewrites elsewhere must not become calculated-column edits or overrides.
    for (const store of [target.cells, settled.document.sheets[target.id].cells])
      for (const [row, col] of storedCellsInRange(store, targetBounds.topLeft.row, targetBounds.topLeft.col,
        targetBounds.bottomRight.row, targetBounds.bottomRight.col, () => budget.charge("maxCellReads", 1))) {
        const key = `${row}:${col}`;
        if (!coords.has(key)) {budget.charge("maxMaterializedCells", 1); coords.set(key, {row, col});}
      }
    const ordered = [...coords.values()].sort((a, b) => {
      budget.charge("maxExpressionSteps", 1); return a.row - b.row || a.col - b.col;
    });
    const tablesResult = yield* planTableRangeEdits(settled, target.id, ordered, registry, limits, budget);
    const result = tablesResult.status === "unchanged" ? authored : tablesResult;
    return result.status === "prepared" ? {...result, validationSteps} : result;
  } catch (error) {
    if (error instanceof OutlineTransferIdentityError) return {status: "rejected", code: "identityExhausted", message: error.message};
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof RangeMoveRuleError || error instanceof RangeMoveReferenceError) return {...reject(error.message), owner: error.owner};
    if (error instanceof TypeError || error instanceof RangeError) return reject(error.message);
    throw error;
  }
}

export function prepareRangeMove(...args: Parameters<typeof planRangeMove>) {
  return runPivotCalculationPlan(planRangeMove(...args));
}
