import {readAuthoredFormat, axisBaseAt, type AuthoredFormatSource} from "./authored-format-base";
import {equalData} from "../internal/equal-data";
import {promoteAndSettle} from "../model/rich-cell-text";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { createSpreadsheetTableColumnNames } from "@msheet/core/tables";
import { normalizeBounds } from "@msheet/core/bounds";
import { CellEditor, readStoredCell, type CellChange, type CellStore } from "../internal/cell-store";
import {equalLiteralText, readHeaderLabel} from "../model/equal-literal-text";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Header labels are authored text, never executable formulas. Materialize
 * normalized names so visible cells and table metadata have one meaning. */
export function writeTableHeaderCells(editor: CellEditor<AuthoredCell>, table: Immutable<SpreadsheetTable>, budget: CalculationBudget, axes: Pick<AuthoredFormatSource, "rowFormats" | "columnFormats"> = {}): void {
  if (!table.hasHeaders) return;
  const {topLeft} = normalizeBounds(table.range);
  for (const column of table.columns) {
    budget.charge("maxMaterializedCells", 1);
    const col = topLeft.col + column.index;
    const previous = editor.read(topLeft.row, col);
    const content = {kind: "literal" as const, input: column.name, value: column.name, source: {kind: "text" as const}};
    if (previous.present && equalLiteralText(previous.value.content, content)) continue;
    const next = {...(previous.present ? previous.value : {}), content};
    if (previous.present && previous.value.content.kind === "literal" && previous.value.content.runs) {
      const source = {cells: null, ...axes};
      const base = readAuthoredFormat(source, topLeft.row, col, previous);
      const {promoted, settled} = promoteAndSettle(previous.value.content, base, axisBaseAt(source, topLeft.row, col));
      const format = equalData(promoted, base) ? previous.value.format : settled;
      if (format) next.format = format; else delete next.format;
    }
    editor.set(topLeft.row, col, next);
  }
}

/** Derive all column names from the final authored header row. Column identities
 * and their definitions survive renames, including swaps and duplicate labels. */
export function prepareTableHeaders(tables: Readonly<Record<string, Immutable<SpreadsheetTable>>>, sheetId: string,
  cells: CellStore<AuthoredCell>, changes: readonly CellChange<AuthoredCell>[], budget: CalculationBudget, axes: Pick<AuthoredFormatSource, "rowFormats" | "columnFormats"> = {}) {
  const next = {...tables};
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  const renamed: {table: Immutable<SpreadsheetTable>; renames: {oldColumnName: string; newColumnName: string}[]}[] = [];
  for (const table of Object.values(tables)) {
    budget.charge("maxCellReads", 1);
    if (table.sheetId !== sheetId || !table.hasHeaders) continue;
    const bounds = normalizeBounds(table.range);
    if (!changes.some(change => change.row === bounds.topLeft.row && change.col >= bounds.topLeft.col && change.col <= bounds.bottomRight.col)) continue;
    const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
    budget.charge("maxMaterializedCells", width);
    const requested = Array.from({length: width}, (_, index) => {
      budget.charge("maxCellReads", 1);
      const cell = readStoredCell<AuthoredCell>(cells, bounds.topLeft.row, bounds.topLeft.col + index);
      return readHeaderLabel(cell.present ? cell.value.content : undefined);
    });
    const names = createSpreadsheetTableColumnNames(width, requested);
    const renames = names.flatMap((name, index) => name === table.columns[index].name ? [] : [{oldColumnName: table.columns[index].name, newColumnName: name}]);
    if (renames.length) {
      next[table.id] = ownData({...table, columns: table.columns.map((column, index) => ({...column, name: names[index]}))});
      renamed.push({table, renames});
    }
    writeTableHeaderCells(editor, next[table.id], budget, axes);
  }
  return {tables: renamed.length ? ownData(next) : tables, renamed, ...editor.finish()};
}
