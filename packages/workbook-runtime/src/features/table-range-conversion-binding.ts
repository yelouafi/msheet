import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type {TableRangeConversion} from "../model/rule-formula-binding";
import type {CalculationBudget} from "../model/calculation-limits";
import {readDocumentRecord as record} from "../model/document-record";
import {ownData, type Immutable} from "../internal/owned-data";
import {decodeDocumentTables} from "./document-tables";

/** Historical geometry only: a converted table need not exist in today's
 * document. Keep formulas, filters and style outside this reference binding. */
export function decodeTableRangeConversion(input: unknown, budget: CalculationBudget): Immutable<TableRangeConversion> {
  const value = record(input, ["kind", "table", "sheetName"]);
  if (value.kind !== "convertTableToRange" || typeof value.sheetName !== "string" || !value.sheetName.trim()) throw new TypeError("Invalid table conversion binding.");
  budget.charge("maxExpressionSteps", value.sheetName.length);
  const table = record(value.table, ["id", "name", "sheetId", "range", "hasHeaders", "showTotals", "columns"]);
  if (typeof table.id !== "string" || typeof table.sheetId !== "string" || !Array.isArray(table.columns)) throw new TypeError("Invalid historical table conversion schema.");
  budget.charge("maxMaterializedCells", table.columns.length);
  for (let i = 0; i < table.columns.length; i++) {
    const column = Object.getOwnPropertyDescriptor(table.columns, String(i));
    if (!column || !("value" in column)) throw new TypeError("Invalid historical table conversion column.");
    record(column.value, ["id", "name", "index"]);
  }
  const decoded = decodeDocumentTables({[table.id]: value.table}, {[table.sheetId]: {
    gridRows: MAX_ROWS, gridCols: MAX_COLS, merges: {},
  }}, [], budget)[table.id];
  return ownData({kind: "convertTableToRange", sheetName: value.sheetName, table: decoded});
}
