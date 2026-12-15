import type {ValidationStep} from "./model/validation-step";
import {doBoundsIntersect, normalizeBounds} from "@msheet/core/bounds";
import {getSpreadsheetTableDataBodyBounds} from "@msheet/core/tables";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {WorkbookCommand} from "./commands";
import type {WorkbookCommandFeedback} from "./command-feedback";
import type {WorkbookState} from "./model/workbook";
import type {Preparation} from "./internal/command-coordinator";
import {ownData, type Immutable} from "./internal/owned-data";
import type {PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import {CalculationLimitError, type CalculationBudget, type CalculationLimits} from "./model/calculation-limits";
import {planUniqueRows, planCompactRows} from "./features/duplicate-rows";
import {validateRowSortRegion} from "./features/row-sort-guards";
import {prepareTableColumnFormula} from "./features/table-column-formula";
import {prepareTableTotalCells} from "./features/table-totals";
import {prepareFilterSnapshotRows} from "./features/filter-snapshot-rows";
import {planCalculatedState} from "./prepare-calculated-state";

/** Detached orchestration. Table geometry and all cell writes settle together;
 * duplicate receipts are released by the outer command only on success. */
export function* planRemoveDuplicates(state: Immutable<WorkbookState>, command: Immutable<Extract<WorkbookCommand, {kind: "range.removeDuplicates" | "table.removeDuplicates"}>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget): PivotCalculationPlan<(Preparation<WorkbookState> & {readonly duplicateRemovals?: WorkbookCommandFeedback["duplicateRemovals"]; readonly validationSteps?: readonly Immutable<ValidationStep>[]})> {
  const reject = (message: string): (Preparation<WorkbookState> & {readonly duplicateRemovals?: WorkbookCommandFeedback["duplicateRemovals"]; readonly validationSteps?: readonly Immutable<ValidationStep>[]}) => ({status: "rejected", code: "invalidRemoveDuplicates", message});
  try {
    const document = state.document;
    const table = command.kind === "table.removeDuplicates" && typeof command.tableId === "string" && Object.hasOwn(document.tables, command.tableId) ? document.tables[command.tableId] : undefined;
    if (command.kind === "table.removeDuplicates" && !table) return reject("The table does not exist.");
    const sheetId = command.kind === "range.removeDuplicates" ? command.sheetId : table!.sheetId;
    if (typeof sheetId !== "string" || !Object.hasOwn(document.sheets, sheetId)) return reject("The worksheet does not exist.");
    const sheet = document.sheets[sheetId];
    if (sheet.protection) return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit removing duplicates."};
    const range = command.kind === "range.removeDuplicates" ? command.range : table!.range;
    if (!range?.start || !range.end || ![range.start.row, range.start.col, range.end.row, range.end.col].every(value => Number.isSafeInteger(value) && value >= 0)) return reject("Expected an in-grid range.");
    const entire = normalizeBounds(range), width = entire.bottomRight.col - entire.topLeft.col + 1;
    if (entire.bottomRight.row >= sheet.gridRows || entire.bottomRight.col >= sheet.gridCols) return reject("The range must be inside the worksheet.");
    if (!Array.isArray(command.columnIndexes)) return reject("Select comparison columns.");
    budget.charge("maxCellReads", command.columnIndexes.length);
    const columns = [...new Set(command.columnIndexes.filter(index => Number.isSafeInteger(index) && index >= 0 && index < width))].sort((a, b) => a - b);
    if (!columns.length) return reject("Select at least one valid comparison column.");
    if (command.kind === "range.removeDuplicates" && (typeof command.hasHeaders !== "boolean" || width * (entire.bottomRight.row - entire.topLeft.row + 1) > 100_000)) return reject("Expected a header option and a range of at most 100,000 cells.");
    const body = table ? getSpreadsheetTableDataBodyBounds(table) : {topLeft: {...entire.topLeft, row: entire.topLeft.row + (command.kind === "range.removeDuplicates" && command.hasHeaders ? 1 : 0)}, bottomRight: entire.bottomRight};
    if (!table && (!body || body.topLeft.row > body.bottomRight.row)) return reject("The range has no data rows.");
    for (const owner of Object.values(document.tables)) {
      budget.charge("maxCellReads", 1);
      if (owner.sheetId === sheetId && owner.id !== table?.id && doBoundsIntersect(entire, normalizeBounds(owner.range))) return reject("The range intersects a table.");
    }
    // Ordinary headers also belong to the checked footprint. Table totals are
    // cleared and recreated, so they must be free of foreign generated owners.
    validateRowSortRegion({sheet, calculated: state.calculation.cells[sheetId] ?? null, generated: state.calculation.generated[sheetId], tables: []}, entire, budget);
    const keepRows = body ? yield* planUniqueRows({bounds: body, columnIndexes: columns, locale: document.settings.locale, cells: sheet.cells, calculated: state.calculation.cells[sheetId] ?? null}, budget) : [];
    const removedRowCount = (body ? body.bottomRight.row - body.topLeft.row + 1 : 0) - keepRows.length;
    const nextRange = {start: entire.topLeft, end: {...entire.bottomRight, row: entire.bottomRight.row - removedRowCount}};
    const feedback = ownData({duplicateRemovals: [{sheetId, ...(table ? {tableId: table.id} : {}), range: nextRange, removedRowCount, uniqueRowCount: keepRows.length}]});
    if (!removedRowCount) return {status: "unchanged", duplicateRemovals: feedback.duplicateRemovals};
    const compacted = yield* planCompactRows(sheet.cells, {topLeft: body!.topLeft, bottomRight: entire.bottomRight}, keepRows, budget);
    // Surviving records retain their exclusions at their compacted row. Removed
    // records drop their flags; cleared tail rows are newly visible.
    const destinations = new Map<number, number>();
    for (let offset = 0; offset < keepRows.length; offset++) {
      budget.charge("maxMaterializedCells", 1);
      destinations.set(keepRows[offset], body!.topLeft.row + offset);
    }
    const mapRow = (row: number) => row < body!.topLeft.row || row > body!.bottomRight.row ? row : destinations.get(row) ?? null;
    let filters = sheet.filters;
    if (filters) {
      const projected = {...filters};
      for (const [id, filter] of Object.entries(filters)) {
        budget.charge("maxCellReads", 1);
        if (!doBoundsIntersect(entire, normalizeBounds(filter.range))) continue;
        const hiddenRows = prepareFilterSnapshotRows(filter.hiddenRows,
          {top: filter.range.start.row + Number(filter.hasHeaders), bottom: filter.range.end.row - Number(filter.hasTotals)}, budget, mapRow);
        if (hiddenRows !== filter.hiddenRows) projected[id] = ownData({...filter, hiddenRows});
      }
      filters = ownData(projected);
    }
    let cells = compacted.cells, tables = document.tables;
    const changes = [...compacted.changes];
    if (table) {
      const filter = table.filter && {...table.filter, hiddenRows: prepareFilterSnapshotRows(table.filter.hiddenRows,
        {top: nextRange.start.row + Number(table.hasHeaders), bottom: nextRange.end.row - Number(!!table.showTotals)}, budget, mapRow)};
      const nextTable = ownData({...table, ...(filter ? {filter} : {}), range: {...table.range, ...nextRange}, columns: table.columns.map(column => {
        const {calculatedFormulaOverrides: previous, ...rest} = column;
        const overrides: Record<number, true> = {};
        for (let offset = 0; offset < keepRows.length; offset++) {
          budget.charge("maxCellReads", 1);
          if (previous?.[keepRows[offset]]) overrides[body!.topLeft.row + offset] = true;
        }
        return {...rest, ...(Object.keys(overrides).length ? {calculatedFormulaOverrides: overrides} : {})};
      })});
      for (const column of nextTable.columns) if (column.calculatedFormula) {
        const result = prepareTableColumnFormula(nextTable, cells, column.id, column.calculatedFormula, "preserve", budget);
        cells = result.cells; changes.push(...result.changes); yield;
      }
      const totals = prepareTableTotalCells(nextTable, cells, budget);
      cells = totals.cells; changes.push(...totals.changes);
      tables = ownData({...tables, [table.id]: nextTable});
    }
    const result = yield* planCalculatedState(ownData({...state, document: {...document, tables, sheets: {...document.sheets, [sheetId]: {...sheet, cells, ...(filters ? {filters} : {})}}}}), {[sheetId]: changes}, registry, limits, budget, true);
    return result.status === "rejected" ? result : {...result, duplicateRemovals: feedback.duplicateRemovals,
      validationSteps: ownData([{command, rowCompaction: {sheetId, bounds: {topLeft: body!.topLeft, bottomRight: entire.bottomRight}, sourceRows: keepRows}}])};
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    if (error instanceof TypeError) return reject(error.message);
    throw error;
  }
}
