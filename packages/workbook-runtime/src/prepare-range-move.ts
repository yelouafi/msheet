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
}, registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget): PivotCalculationPlan<Preparation<WorkbookState>> {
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
    const bounds = normalizeBounds(range);
    const rows = Math.max(target.gridRows, start.row + bounds.bottomRight.row - bounds.topLeft.row + 1);
    const cols = Math.max(target.gridCols, start.col + bounds.bottomRight.col - bounds.topLeft.col + 1);
    if (![rows, cols].every(value => Number.isSafeInteger(value) && value > 0 && value < Number.MAX_SAFE_INTEGER))
      return reject("Range move exceeds valid worksheet dimensions.");
    const sourceHost = {...source, rows: source.gridRows, cols: source.gridCols};
    const targetHost = {...target, rows, cols};
    const {end} = getCopyRangeGeometry(sourceHost, targetHost, bounds, start);
    if (source.id === target.id && bounds.topLeft.row === start.row && bounds.topLeft.col === start.col) return {status: "unchanged"};
    validateMoveRangeOwners({...sourceHost, calculated: state.calculation.cells[source.id] ?? null, generated: state.calculation.generated[source.id]},
      {...targetHost, calculated: state.calculation.cells[target.id] ?? null, generated: state.calculation.generated[target.id]}, bounds, start, budget, document.tables);
    const sheets = {...document.sheets, [target.id]: {...target, gridRows: rows, gridCols: cols}};
    const hosts = document.sheetOrder.map(id => ({...sheets[id], rows: sheets[id].gridRows, cols: sheets[id].gridCols}));
    const nameScope = createMoveFormulaNameScope(Object.values(document.namedRanges), hosts, source.id, target.id, document.settings.workbookName, budget);
    // Whole columns (rows) cut to the top (left) edge: formula rewrites see the whole worksheet height (width).
    const wholeColumns = bounds.topLeft.row === 0 && bounds.bottomRight.row === source.gridRows - 1 && start.row === 0;
    const wholeRows = bounds.topLeft.col === 0 && bounds.bottomRight.col === source.gridCols - 1 && start.col === 0;
    const formulaBounds = {topLeft: {row: wholeColumns ? 0 : bounds.topLeft.row, col: wholeRows ? 0 : bounds.topLeft.col},
      bottomRight: {row: wholeColumns ? MAX_ROWS - 1 : bounds.bottomRight.row, col: wholeRows ? MAX_COLS - 1 : bounds.bottomRight.col}};
    const move = {bounds, start, nameScope, formulaBounds};
    const cells = yield* planMoveRangeCells(hosts, source.id, target.id, bounds, start, budget, nameScope, registry, formulaBounds);
    const changes = new Map(cells.map(change => [change.sheetId, change]));
    const borders = moveRangeBorders({...sourceHost, edges: source.borderEdges}, {...targetHost, edges: target.borderEdges},
      bounds, start, state.identities.nextBorderOrder, budget);
    const grownNames = prepareNameGridGrowth(document.namedRanges, document.sheets, sheets, budget);
    const grown = ownData({...state, document: {...document, sheets, namedRanges: grownNames}});
    const rules = prepareMoveRuleCollections(grown, move, budget, registry);
    const targetBounds = {topLeft: start, bottomRight: end};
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
    const direct = {bounds, start, sourceSheetId: source.id, targetSheetId: target.id, targetSheetName: target.name};
    const namedRanges = moveDefinedNames(grownNames, hosts, move, budget, registry);
    const sheetObjects = moveChartReferences(document.sheetObjects, direct, budget);
    const pivotSources = movePivotSources(document.pivotSources, direct, budget);
    const tables = {...document.tables};
    for (const id in tables) if (Object.hasOwn(tables, id)) {
      budget.charge("maxCellReads", 1);
      const table = tables[id], host = sheets[table.sheetId];
      tables[id] = moveTableFormulas(table, host, {sourceSheetName: source.name, targetSheetName: target.name,
        sourceStart: formulaBounds.topLeft, sourceEnd: formulaBounds.bottomRight, targetStart: start}, changes.get(host.id)?.cells ?? host.cells, budget);
    }
    const movedDocument = {sheets, namedRanges, sheetObjects, pivotSources, tables} satisfies ReferenceMoveDocumentFields;
    const candidate = ownData({...state, identities: {...state.identities, nextRule: rules.nextRule, nextBorderOrder: borders.nextOrder},
      document: {...document, ...movedDocument}});
    if (!cells.length && equalData(candidate.document, document) && equalData(candidate.identities, state.identities))
      return {status: "unchanged"};
    const prepared: Parameters<typeof planAuthoredWorkbookChanges>[1] = Object.fromEntries(cells.map(change =>
      [change.sheetId, {...change, tableOverrideChanges: change.sheetId === target.id
        ? change.changes.filter(cell => isCoordInBounds(targetBounds, cell)) : [], requiredRows: sheets[change.sheetId].gridRows, requiredCols: sheets[change.sheetId].gridCols}]));
    const authored = yield* planAuthoredWorkbookChanges(candidate, prepared, registry, limits, budget, {incremental: false, placement: true});
    if (authored.status !== "prepared") return authored;
    // Table expansion and inference cannot change a workbook with no tables.
    // Avoid scanning and sorting its entire destination after calculation.
    if (Object.keys(authored.state.document.tables).length === 0) return authored;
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
    return tablesResult.status === "unchanged" ? authored : tablesResult;
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof RangeMoveRuleError || error instanceof RangeMoveReferenceError) return {...reject(error.message), owner: error.owner};
    if (error instanceof TypeError || error instanceof RangeError) return reject(error.message);
    throw error;
  }
}

export function prepareRangeMove(...args: Parameters<typeof planRangeMove>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planRangeMove(...args));
}
