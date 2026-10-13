import {PackedCellCodec} from "../internal/packed-cell-codec";
import { normalizeBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableDataBodyBounds, getSpreadsheetTableTotalRowIndex } from "@msheet/core/tables";
import type { SpreadsheetTableColumnTotal, SpreadsheetTableTotalFunction } from "@msheet/core/types";
import type { AuthoredTable as SpreadsheetTable } from "../model/workbook";
import { encodeStructuredReferenceColumn } from "@msheet/formula/structured-reference-syntax";
import { CellEditor, type CellStore } from "../internal/cell-store";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredCell, CellContent } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

const SUBTOTAL_FUNCTIONS = {average: 101, count: 103, countNums: 102, max: 104, min: 105, stdDev: 107, sum: 109, var: 110} satisfies
  Record<Exclude<SpreadsheetTableTotalFunction, "none">, number>;

export type TableTotalDefinition = {readonly kind: "none"}
  | {readonly kind: "aggregate"; readonly function: Exclude<SpreadsheetTableTotalFunction, "none">}
  | {readonly kind: "formula"; readonly formula: string};

/** Stable-ID metadata editing only; visibility and row geometry are separate. */
export function prepareTableColumnTotal(table: Immutable<SpreadsheetTable>, columnId: string, definition: Immutable<TableTotalDefinition>): Immutable<SpreadsheetTable> {
  const index = table.columns.findIndex(column => column.id === columnId);
  if (typeof columnId !== "string" || index < 0) throw new TypeError("The table column does not exist.");
  if (!definition) throw new TypeError("Expected a total definition.");
  let total: SpreadsheetTableColumnTotal | undefined;
  switch (definition.kind) {
    case "none": break;
    case "aggregate":
      if (!Object.hasOwn(SUBTOTAL_FUNCTIONS, definition.function)) throw new TypeError("Invalid total function.");
      total = {function: definition.function}; break;
    case "formula":
      if (typeof definition.formula !== "string" || !definition.formula.trim().startsWith("=") || !definition.formula.trim().slice(1).trim()) throw new TypeError("Expected a canonical total formula.");
      total = {function: "none", customFormula: definition.formula.trim()}; break;
    default: throw new TypeError("Invalid total definition.");
  }
  const column = table.columns[index];
  if (equalData(total, column.total) && column.totalOverride === undefined) return table;
  const {total: _previous, totalOverride: _override, ...rest} = column;
  return ownData({...table, columns: table.columns.map((value, at) => at === index ? {...rest, ...(total ? {total} : {})} : value)});
}

/** Materialize total content without discarding cell-owned presentation or
 * annotations. Empty bodies retain configured aggregates without inventing a
 * reference to non-data cells; geometry changes must rematerialize totals. */
export function prepareTableTotalCells(table: Immutable<SpreadsheetTable>, cells: CellStore<AuthoredCell>, budget: CalculationBudget, columnId?: string) {
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  const columns = columnId === undefined ? table.columns : table.columns.filter(column => column.id === columnId);
  if (columnId !== undefined && (typeof columnId !== "string" || columns.length !== 1)) throw new TypeError("Expected one existing total column.");
  const row = getSpreadsheetTableTotalRowIndex(table);
  if (row === null) return editor.finish();
  const bounds = normalizeBounds(table.range), body = getSpreadsheetTableDataBodyBounds(table);
  const seen = new Set<number>();
  for (const column of columns) {
    budget.charge("maxCellReads", 1);
    if (!Number.isSafeInteger(column.index) || column.index < 0 || column.index > bounds.bottomRight.col - bounds.topLeft.col || seen.has(column.index))
      throw new TypeError("Invalid table total column geometry.");
    seen.add(column.index);
    let formula = column.total?.customFormula;
    const fn = column.total?.function ?? "none";
    if (fn !== "none" && !Object.hasOwn(SUBTOTAL_FUNCTIONS, fn)) throw new TypeError("Invalid total function.");
    if (formula !== undefined && (typeof formula !== "string" || !formula.startsWith("=") || !formula.slice(1).trim())) throw new TypeError("Invalid custom total formula.");
    if (formula === undefined && fn !== "none" && body) {
      budget.charge("maxDependencyEdges", 1);
      formula = `=SUBTOTAL(${SUBTOTAL_FUNCTIONS[fn]},${table.name}[${encodeStructuredReferenceColumn(column.name)}])`;
    }
    const content: Immutable<CellContent> = column.totalOverride ?? (formula !== undefined ? {kind: "formula", formula}
      : {kind: "literal", input: column.index === 0 ? "Total" : "", value: column.index === 0 ? "Total" : null,
        ...(column.index === 0 ? {source: {kind: "text" as const}} : {})});
    const col = bounds.topLeft.col + column.index, previous = editor.read(row, col);
    if (previous.present && equalData(previous.value.content, content)) continue;
    const next = {...(previous.present ? previous.value : {}), content};
    budget.charge("maxMaterializedCells", 1);
    if (content.kind === "literal" && content.input === "" && Object.keys(next).length === 1) editor.delete(row, col);
    else editor.set(row, col, next);
  }
  return editor.finish();
}
