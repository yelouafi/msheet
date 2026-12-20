import {PackedCellCodec} from "../internal/packed-cell-codec";
import type { AuthoredTable as SpreadsheetTable } from "../model/workbook";
import { prepareTableTotalCells } from "./table-totals";
import { getSpreadsheetTableDataBodyBounds } from "@msheet/core/tables";
import { translateFormulaReferences } from "@msheet/formula-language";
import { CellEditor, readStoredCell, type CellStore } from "../internal/cell-store";
import {equalLiteralText} from "../model/equal-literal-text";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredCell, AuthoredSheet } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import {ownData} from "../internal/owned-data";
import {writeTableHeaderCells} from "./table-headers";

/** Explicit adapter import only. Capture worksheet content that differs from
 * table definitions as authored overrides before strict owner validation. */
export function reconcileDocumentTableContent(tables: Readonly<Record<string, Immutable<SpreadsheetTable>>>,
  sheets: Readonly<Record<string, Immutable<AuthoredSheet>>>, input: unknown, budget: CalculationBudget) {
  if (!Array.isArray(input)) throw new TypeError("Invalid import table reconciliation list.");
  budget.charge("maxMaterializedCells", input.length);
  const ids: string[] = [], seen = new Set<string>();
  for (let index = 0; index < input.length; index++) {
    const field = Object.getOwnPropertyDescriptor(input, String(index));
    if (!field || !("value" in field) || typeof field.value !== "string" || !Object.hasOwn(tables, field.value) || seen.has(field.value))
      throw new TypeError("Invalid import table reconciliation identity.");
    ids.push(field.value); seen.add(field.value);
  }
  const nextSheets = {...sheets}, nextTables = {...tables};
  for (const id of ids) {
    const table = tables[id], sheet = nextSheets[table.sheetId], editor = new CellEditor<AuthoredCell>(sheet.cells, new PackedCellCodec<AuthoredCell>());
    writeTableHeaderCells(editor, table, budget, sheet);
    const cells = editor.finish().cells, body = getSpreadsheetTableDataBodyBounds(table);
    const totalChanges = new Map(prepareTableTotalCells(table, cells, budget).changes.map(change => [change.col, change]));
    const columns = table.columns.map(column => {
      const col = table.range.start.col + column.index;
      const overrides = {...column.calculatedFormulaOverrides};
      if (body && column.calculatedFormula !== undefined) for (let row = body.topLeft.row; row <= body.bottomRight.row; row++) {
        budget.charge("maxCellReads", 1);
        if (overrides[row]) continue;
        budget.charge("maxDependencyEdges", 1);
        const formula = translateFormulaReferences(column.calculatedFormula, row - body.topLeft.row, 0);
        const previous = readStoredCell<AuthoredCell>(cells, row, col);
        if (!previous.present || previous.value.content.kind !== "formula" || previous.value.content.formula !== formula) {
          budget.charge("maxMaterializedCells", 1); overrides[row] = true;
        }
      }
      const total = column.totalOverride === undefined ? totalChanges.get(col) : undefined;
      const previousTotal = total ? readStoredCell<AuthoredCell>(cells, total.row, col) : null;
      return {...column, ...(Object.keys(overrides).length ? {calculatedFormulaOverrides: overrides} : {}),
        ...(previousTotal ? {totalOverride: previousTotal.present ? previousTotal.value.content : {kind: "literal" as const, input: "", value: null}} : {})};
    });
    nextTables[id] = ownData({...table, columns});
    nextSheets[table.sheetId] = ownData({...sheet, cells});
  }
  return ownData({tables: nextTables, sheets: nextSheets});
}

/** Validate authored cells against already decoded table owners. Overrides are
 * explicit authorship, including cleared cells, and are never rematerialized.
 * Visible totals must match either the definition or the explicit override. */
export function validateDocumentTableContent(
  tables: Readonly<Record<string, Immutable<SpreadsheetTable>>>,
  sheets: Readonly<Record<string, {readonly cells: CellStore<AuthoredCell>}>>,
  budget: CalculationBudget,
) {
  for (const table of Object.values(tables)) {
    budget.charge("maxCellReads", 1);
    if (!Object.hasOwn(sheets, table.sheetId)) throw new TypeError("Missing table content worksheet.");
    const cells = sheets[table.sheetId].cells, body = getSpreadsheetTableDataBodyBounds(table);
    if (prepareTableTotalCells(table, cells, budget).changes.length)
      throw new TypeError("Table total cells disagree with their definitions or overrides.");
    for (const column of table.columns) {
      budget.charge("maxCellReads", 1);
      const col = table.range.start.col + column.index;
      if (table.hasHeaders) {
        const header = readStoredCell<AuthoredCell>(cells, table.range.start.row, col);
        if (!header.present || !equalLiteralText(header.value.content,
          {kind: "literal", input: column.name, value: column.name, source: {kind: "text"}})) {
          throw new TypeError("Table header cells disagree with column names.");
        }
      }
      if (!body || column.calculatedFormula === undefined) continue;
      for (let row = body.topLeft.row; row <= body.bottomRight.row; row++) {
        budget.charge("maxCellReads", 1);
        if (column.calculatedFormulaOverrides?.[row]) continue;
        budget.charge("maxDependencyEdges", 1);
        const expected = translateFormulaReferences(column.calculatedFormula, row - body.topLeft.row, 0);
        const cell = readStoredCell<AuthoredCell>(cells, row, col);
        if (!cell.present || cell.value.content.kind !== "formula" || cell.value.content.formula !== expected)
          throw new TypeError("Calculated-column cell disagrees with its definition without an override.");
      }
    }
  }
}
