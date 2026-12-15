import {readSheetFilteredRows} from "./read-sheet-filtered-rows";
import { readVisibleRanges } from "./read-visible-ranges";
import {concreteEffectiveFormat} from "./model/resolved-format";
import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import type { ValidationRowPermutation } from "./model/validation-step";
import { normalizeBounds } from "@msheet/core/bounds";
import { checkSortProtection } from "./features/sort-protection";
import { getSpreadsheetTableDataBodyBounds } from "@msheet/core/tables";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { WorkbookCommand } from "./commands";
import type { WorkbookState } from "./model/workbook";
import type { Preparation } from "./internal/command-coordinator";
import { ownData, type Immutable } from "./internal/owned-data";
import { equalData } from "./internal/equal-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import { prepareRowSortPlan } from "./features/row-sort-plan";
import { validateRowSortRegion } from "./features/row-sort-guards";
import { planRowCellPermutation } from "./features/row-cell-permutation";
import { prepareRowBorderPermutation } from "./features/row-border-permutation";
import { prepareRowTablePermutation } from "./features/row-table-permutation";
import {planCalculatedState} from "./prepare-calculated-state";
import { createCandidateFormatReader } from "./create-candidate-format-reader";

/** Root composition only. Features receive one immutable source and narrow
 * inputs; all provisional writes are discarded if any participant fails. The
 * outer command finalizer recalculates visibility dependents and refreshes Pivots before publication. */
export function *planSort(state: Immutable<WorkbookState>, command: Immutable<Extract<WorkbookCommand, {kind: "range.sort" | "table.sort"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget): PivotCalculationPlan<Preparation<WorkbookState> & {readonly rowPermutation?: Immutable<ValidationRowPermutation>}> {
  const reject = (message: string): Preparation<WorkbookState> => ({status: "rejected", code: "invalidSort", message});
  const document = state.document;
  const table = command.kind === "table.sort" && typeof command.tableId === "string" && Object.hasOwn(document.tables, command.tableId)
    ? document.tables[command.tableId] : undefined;
  if (command.kind === "table.sort" && !table) return reject("The sort table does not exist.");
  if (table?.style?.showHeaderRow === false) return reject("Show table headers before sorting the table.");
  const sheetId = command.kind === "range.sort" ? command.sheetId : table!.sheetId;
  if (typeof sheetId !== "string" || !Object.hasOwn(document.sheets, sheetId)) return reject("The sort worksheet does not exist.");
  const sheet = document.sheets[sheetId];
  try {
    const range = command.kind === "range.sort" ? command.range : table!.range;
    if (!range?.start || !range.end || ![range.start.row, range.start.col, range.end.row, range.end.col].every(value => Number.isSafeInteger(value) && value >= 0))
      return reject("Expected an in-grid sort range.");
    const entire = normalizeBounds(range);
    if (entire.bottomRight.row >= sheet.gridRows || entire.bottomRight.col >= sheet.gridCols) return reject("Sort range must be inside the worksheet.");
    if (command.kind === "range.sort" && typeof command.hasHeaders !== "boolean") return reject("Specify whether the sort range includes headers.");
    const body = table ? getSpreadsheetTableDataBodyBounds(table) : {
      topLeft: {...entire.topLeft, row: entire.topLeft.row + (command.kind === "range.sort" && command.hasHeaders ? 1 : 0)}, bottomRight: entire.bottomRight,
    };
    if (!body || body.topLeft.row > body.bottomRight.row) return reject("The sort range has no data rows.");
    const protectedRange = checkSortProtection(sheet.protection, sheet.cells, body, budget, sheet);
    if (protectedRange) return protectedRange;
    validateRowSortRegion({sheet, calculated: state.calculation.cells[sheetId] ?? null,
      generated: state.calculation.generated[sheetId], tables: Object.values(document.tables)}, body, budget);
    let formats: ReturnType<typeof createCandidateFormatReader> | undefined;
    const readEffectiveFormat = (row: number, col: number) => {
      formats ??= createCandidateFormatReader(state, registry, budget, limits);
      return concreteEffectiveFormat(formats.read(sheetId, {row, col}));
    };
    const filteredRows = readSheetFilteredRows(state.document, sheetId);
    const visibleRanges = readVisibleRanges({hiddenRows: sheet.hiddenRows, filteredRows, rowGroups: sheet.rowGroups},
      [{start: body.topLeft, end: {row: body.bottomRight.row, col: body.topLeft.col}}], budget);
    const visibleRows: number[] = [];
    for (const range of visibleRanges) for (let row = range.start.row; row <= range.end.row; row++) {
      budget.charge("maxMaterializedCells", 1);
      visibleRows.push(row);
    }
    const plan = prepareRowSortPlan({range: {start: body.topLeft, end: body.bottomRight}, grid: {rows: sheet.gridRows, cols: sheet.gridCols},
      visibleRows, keys: command.keys, locale: document.settings.locale, cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null,
      tables: Object.values(document.tables).filter(item => item.sheetId === sheetId),
      readEffectiveFormat}, budget);
    const cells = yield* planRowCellPermutation(sheet.cells, body, plan.sourceRows, budget, sheet);
    const borderEdges = prepareRowBorderPermutation(sheet.borderEdges, body, plan.sourceRows, budget);
    let tables = prepareRowTablePermutation(document.tables, sheetId, body, plan.sourceRows, budget);
    let filters = sheet.filters;
    // The existing filter schema displays the primary key. All keys participate
    // in this command's stable row ordering.
    if (table) {
      const current = tables[table.id], filter = {...current.filter, hiddenRows: current.filter?.hiddenRows ?? {}, criteria: current.filter?.criteria ?? {}, sort: plan.keys[0]};
      if (!equalData(filter, current.filter)) tables = ownData({...tables, [table.id]: {...current, filter}});
    } else if (filters && command.kind === "range.sort") {
      for (const [id, filter] of Object.entries(filters)) {
        const bounds = normalizeBounds(filter.range);
        const filterBody = {topLeft: {...bounds.topLeft, row: bounds.topLeft.row + (filter.hasHeaders ? 1 : 0)},
          bottomRight: {...bounds.bottomRight, row: bounds.bottomRight.row - (filter.hasTotals ? 1 : 0)}};
        if (!equalData(filterBody, body)) continue;
        const next = {...filter, sort: plan.keys[0]};
        if (!equalData(next, filter)) filters = ownData({...filters, [id]: next});
      }
    }
    if (!cells.changes.length && borderEdges === sheet.borderEdges
      && tables === document.tables && filters === sheet.filters) return {status: "unchanged"};
    const candidate = ownData({...state, document: {...document, tables, sheets: {...document.sheets, [sheetId]: {
      ...sheet, cells: cells.cells, borderEdges,
      ...(filters ? {filters} : {}),
    }}}});
    const prepared = (yield* planCalculatedState(candidate, {[sheetId]: cells.changes}, registry, limits, budget, true));
    return prepared.status === "prepared" ? {...prepared, rowPermutation: ownData({sheetId, bounds: body, sourceRows: plan.sourceRows})} : prepared;
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return reject(error.message);
    throw error;
  }
}

export function prepareSort(...args: Parameters<typeof planSort>): Preparation<WorkbookState> & {readonly rowPermutation?: Immutable<ValidationRowPermutation>} {
  return runPivotCalculationPlan(planSort(...args));
}
