import type {CellCoord} from "@msheet/core/types";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { doBoundsIntersect, normalizeBounds } from "@msheet/core/bounds";
import { createSpreadsheetTableColumnNames, createSpreadsheetTableColumns, normalizeSpreadsheetTableNameKey, normalizeSpreadsheetTableStyleOptions } from "@msheet/core/tables";
import { prepareTableName } from "./table-name";
import type { WorkbookCommand } from "../commands";
import type { CommandRejection } from "../command-rejection";
import { ownData, type Immutable } from "../internal/owned-data";
import { readStoredCell, storedCellsInRange, type CellStore } from "../internal/cell-store";
import type { AuthoredCell, AuthoredSheet, CalculatedCell } from "../model/workbook";
import type { GeneratedSheet } from "../model/generated-sheet";
import type { CalculationBudget } from "../model/calculation-limits";

/** Creates table metadata from explicit read capabilities; publication and
 * dependent calculation belong to the command coordinator. */
export function prepareTableCreation(input: {
  readonly id: string;
  readonly sheet: Immutable<Pick<AuthoredSheet, "gridRows" | "gridCols" | "cells" | "merges">>;
  readonly tables: readonly Immutable<SpreadsheetTable>[];
  readonly definedNames: readonly string[];
  readonly generated: Immutable<GeneratedSheet> | undefined;
  readonly calculated: CellStore<CalculatedCell>;
}, command: Immutable<Extract<WorkbookCommand, {kind: "table.create"}>>, budget: CalculationBudget):
  {status: "prepared"; table: Immutable<SpreadsheetTable>} | CommandRejection {
  const reject = (code: string, message: string): CommandRejection => ({status: "rejected", code, message});
  const valid = (coord: Immutable<CellCoord>) => coord && Number.isSafeInteger(coord.row) && Number.isSafeInteger(coord.col)
    && coord.row >= 0 && coord.col >= 0 && coord.row < input.sheet.gridRows && coord.col < input.sheet.gridCols;
  if (!valid(command.start) || !valid(command.end ?? command.start)) return reject("invalidTableRange", "Table coordinates must be inside the worksheet.");
  if (command.hasHeaders !== undefined && typeof command.hasHeaders !== "boolean") return reject("invalidTableHeaders", "Expected a header flag.");
  if (command.name !== undefined && typeof command.name !== "string") return reject("invalidTableName", "Expected a table name.");
  const occupied = new Set([...input.definedNames, ...input.tables.map(table => table.name)].map(normalizeSpreadsheetTableNameKey));
  let name = command.name?.trim();
  if (!name) {
    let index = 1;
    while (occupied.has(normalizeSpreadsheetTableNameKey(`Table${index}`))) {budget.charge("maxMaterializedCells", 1); index++;}
    name = `Table${index}`;
  }
  const named = prepareTableName(name, [...occupied]);
  if (named.status === "rejected") return named;
  const bounds = normalizeBounds({start: command.start, end: command.end ?? command.start});
  const collision = () => reject("tableCollision", "Table overlaps an existing table, merge, PivotTable result, or spilled array.");
  for (const table of input.tables) {
    budget.charge("maxCellReads", 1);
    if (table.sheetId === command.sheetId && doBoundsIntersect(bounds, normalizeBounds(table.range))) return collision();
  }
  for (const range of [...Object.values(input.sheet.merges), ...(input.generated?.regions ?? []).map(region => region.range)]) {
    budget.charge("maxCellReads", 1);
    if (doBoundsIntersect(bounds, normalizeBounds(range))) return collision();
  }
  for (const [, , cell] of storedCellsInRange(input.calculated, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col)) {
    budget.charge("maxCellReads", 1);
    if (cell.spill) return collision();
  }
  const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
  budget.charge("maxMaterializedCells", width);
  const hasHeaders = command.hasHeaders ?? true;
  const requested = hasHeaders ? Array.from({length: width}, (_, index) => {
    budget.charge("maxCellReads", 1);
    const cell = readStoredCell<AuthoredCell>(input.sheet.cells, bounds.topLeft.row, bounds.topLeft.col + index);
    return cell.present ? cell.value.content.kind === "formula" ? cell.value.content.formula
        : cell.value.content.source?.kind === "text" && typeof cell.value.content.value === "string" ? cell.value.content.value : cell.value.content.input : undefined;
  }) : [];
  return {status: "prepared", table: ownData({id: input.id, name, sheetId: command.sheetId,
    range: {start: bounds.topLeft, end: bounds.bottomRight}, hasHeaders,
    style: normalizeSpreadsheetTableStyleOptions(undefined), columns: createSpreadsheetTableColumns(createSpreadsheetTableColumnNames(width, requested))})};
}
