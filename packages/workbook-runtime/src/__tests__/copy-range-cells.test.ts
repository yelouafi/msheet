import {expect, it} from "vitest";
import {copyRangeCells} from "../features/copy-range-cells";
import {CellEditor, readStoredCell, storedCells, type CellStore} from "../internal/cell-store";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {AuthoredCell} from "../model/workbook";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const source = (cells: CellStore<AuthoredCell>) => ({cells, rows: 1000000, cols: 1000, name: "Sheet1"});
const content = (input: string): AuthoredCell => ({content: {kind: "literal", input, value: input}});
const read = (cells: CellStore<AuthoredCell>, row: number, col: number) => {const result = readStoredCell(cells, row, col); return result.present ? result.value : undefined;};
it("copies overlapping source cells from the original snapshot and clears copied blanks", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 0, {...content("first"), note: {author: "Ada", text: "note"}});
  editor.set(0, 1, {content: {kind: "formula", formula: "=A1+$A$1"}, format: {bold: true}});
  editor.set(0, 3, content("stale")); const cells = editor.finish().cells;
  const result = copyRangeCells(source(cells), source(cells), {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 2}}, {row: 0, col: 1}, budget());
  expect(read(result.cells, 0, 1)).toEqual(read(cells, 0, 0));
  expect(read(result.cells, 0, 2)).toEqual({content: {kind: "formula", formula: "=B1+$A$1"}, format: {bold: true}});
  expect(read(result.cells, 0, 3)).toBeUndefined();
  expect(read(cells, 0, 3)?.content).toEqual(content("stale").content);
  expect(result.changes.map(change => [change.row, change.col])).toEqual([[0, 1], [0, 3], [0, 2]]);
});
it("copies a million-row sparse region with work proportional to stored data", () => {
  const editor = new CellEditor<AuthoredCell>(null); editor.set(999999, 0, content("last")); const cells = editor.finish().cells;
  const result = copyRangeCells(source(cells), source(null), {topLeft: {row: 0, col: 0}, bottomRight: {row: 999999, col: 0}}, {row: 0, col: 1},
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 20, maxMaterializedCells: 2})));
  expect([...storedCells(result.cells)]).toHaveLength(1);
  expect(read(result.cells, 999999, 1)).toEqual(content("last"));
});
it("returns net changes only, including an identical destination and self-copy", () => {
  const editor = new CellEditor<AuthoredCell>(null); editor.set(0, 0, content("same")); editor.set(0, 1, content("same")); const cells = editor.finish().cells;
  const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}};
  for (const col of [0, 1]) {
    const result = copyRangeCells(source(cells), source(cells), bounds, {row: 0, col}, budget());
    expect(result.changes).toEqual([]); expect(result.cells).toBe(cells);
  }
});
it("rejects overflow and exhausted work without changing either original store", () => {
  const editor = new CellEditor<AuthoredCell>(null); editor.set(0, 0, content("source")); const cells = editor.finish().cells;
  const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 1}};
  expect(() => copyRangeCells(source(cells), source(null), bounds, {row: 999999, col: 0}, budget())).toThrow("destination");
  const targetEditor = new CellEditor<AuthoredCell>(null); targetEditor.set(0, 1, content("target")); const targetCells = targetEditor.finish().cells;
  expect(() => copyRangeCells(source(cells), source(targetCells), bounds, {row: 0, col: 1},
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow();
  expect([...storedCells(targetCells)]).toEqual([[0, 1, content("target")]]);
  expect([...storedCells(cells)]).toEqual([[0, 0, content("source")]]);
});
