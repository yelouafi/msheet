import {expect, it} from "vitest";
import {fillRangeCells} from "../features/fill-range-cells";
import {CellEditor, readStoredCell, type CellStore} from "../internal/cell-store";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {createEmptyWorkbook} from "../model/create-workbook";
import type {AuthoredCell} from "../model/workbook";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const settings = createEmptyWorkbook().document.settings;
const sheet = (cells: CellStore<AuthoredCell>) => ({cells, name: "Sheet1", rows: 1000000, cols: 1000});
const read = (cells: CellStore<AuthoredCell>, row: number, col = 0) => {const found = readStoredCell(cells, row, col); return found.present ? found.value : undefined;};
const text = (input: string): AuthoredCell => ({content: {kind: "literal", input, value: input}});
const range = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
it("copies captured edge formulas and annotations while clearing blank lanes", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 0, {content: {kind: "formula", formula: "=C1+$D$1"}, note: {author: "Ada", text: "seed"}, format: {bold: true}});
  editor.set(2, 1, text("clear"));
  const cells = editor.finish().cells;
  const result = fillRangeCells(sheet(cells), range, "down", {kind: "copy"}, budget());
  expect(read(result.cells, 3)).toEqual({content: {kind: "formula", formula: "=C4+$D$1"}, note: {author: "Ada", text: "seed"}, format: {bold: true}});
  expect(read(result.cells, 2, 1)).toBeUndefined();
  expect(read(result.cells, 0)).toEqual(read(cells, 0));
  expect(read(cells, 2, 1)).toEqual(text("clear"));
});
it.each(["up", "left", "right"] as const)("copies the correct source edge for %s", direction => {
  const horizontal = direction !== "up", sourceIndex = direction === "right" ? 0 : 3;
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(horizontal ? 0 : sourceIndex, horizontal ? sourceIndex : 0, text("seed"));
  const cells = editor.finish().cells;
  const result = fillRangeCells(sheet(cells), {start: {row: 0, col: 0}, end: {row: horizontal ? 0 : 3, col: horizontal ? 3 : 0}}, direction, {kind: "copy"}, budget());
  for (let index = 0; index <= 3; index++) expect(read(result.cells, horizontal ? 0 : index, horizontal ? index : 0)).toEqual(text("seed"));
});
it("uses settled series values, preserves destination notes and skips cells beyond the stop", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 0, {content: {kind: "formula", formula: "=1+1"}, format: {bold: true}, note: {author: "Ada", text: "source"}});
  editor.set(1, 0, {...text("old"), note: {author: "Bob", text: "destination"}, format: {italic: true}});
  editor.set(3, 0, text("past stop"));
  editor.set(1, 1, text("no seed"));
  const cells = editor.finish().cells;
  let seeds = 0;
  const result = fillRangeCells(sheet(cells), range, "down", {kind: "series", settings,
    options: {seriesType: "number", step: 1, stopValue: 4}, readSeed: () => {seeds++; return {input: "=1+1", numericValue: 2};}}, budget());
  expect(seeds).toBe(1);
  expect(read(result.cells, 1)).toMatchObject({content: {kind: "literal", value: {kind: "number", value: 3}}, format: {bold: true}, note: {author: "Bob", text: "destination"}});
  expect(read(result.cells, 2)?.content).toMatchObject({kind: "literal", value: {kind: "number", value: 4}});
  expect(read(result.cells, 2)?.note).toBeUndefined();
  expect(read(result.cells, 3)).toEqual(text("past stop"));
  expect(read(result.cells, 1, 1)).toEqual(text("no seed"));
});
it("clears sparse blank-source fills without enumerating a million empty cells", () => {
  const editor = new CellEditor<AuthoredCell>(null); editor.set(999999, 0, text("clear")); const cells = editor.finish().cells;
  const result = fillRangeCells(sheet(cells), {start: {row: 0, col: 0}, end: {row: 999999, col: 0}}, "down", {kind: "copy"},
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 20, maxMaterializedCells: 2})));
  expect(result.cells).toBeNull(); expect(result.changes).toHaveLength(1);
});
it("reports no change for identical fills and leaves the original intact on exhaustion", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 0; row <= 3; row++) editor.set(row, 0, text("same"));
  const cells = editor.finish().cells;
  const result = fillRangeCells(sheet(cells), range, "down", {kind: "copy"}, budget());
  expect(result.cells).toBe(cells); expect(result.changes).toEqual([]);
  expect(() => fillRangeCells(sheet(cells), range, "down", {kind: "copy"},
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 2})))).toThrow("maxMaterializedCells");
  expect(read(cells, 1)).toEqual(text("same"));
});
it("records semantic transfer coverage even when series values are already identical", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 0; row < 4; row++) editor.set(row, 0, {
    content: {kind: "literal", input: String(row + 1), value: {kind: "number", value: row + 1}, source: {kind: "number", fractionDigits: 0, isPercent: false}},
  });
  const cells = editor.finish().cells;
  const result = fillRangeCells(sheet(cells), range, "down", {kind: "series", settings,
    options: {seriesType: "number", step: 1, stopValue: 3}, readSeed: () => ({input: "1", numericValue: 1})}, budget());
  expect(result.changes).toEqual([]);
  expect(result.transferRanges).toEqual([{topLeft: {row: 1, col: 0}, bottomRight: {row: 2, col: 0}}]);
  expect(Object.isFrozen(result.transferRanges[0].bottomRight)).toBe(true);
});
it("records successful upward series coverage after skipping distant cells past the stop", () => {
  const editor = new CellEditor<AuthoredCell>(null); editor.set(3, 0, text("seed")); const cells = editor.finish().cells;
  const result = fillRangeCells(sheet(cells), range, "up", {kind: "series", settings,
    options: {seriesType: "number", step: 1, stopValue: 3}, readSeed: () => ({input: "1", numericValue: 1})}, budget());
  expect(result.transferRanges).toEqual([{topLeft: {row: 1, col: 0}, bottomRight: {row: 2, col: 0}}]);
  expect(read(result.cells, 0)).toBeUndefined();
  expect(read(result.cells, 1)?.content).toMatchObject({value: {kind: "number", value: 3}});
});
it("represents full blank-copy coverage as one rectangle and empty fills as no coverage", () => {
  const result = fillRangeCells(sheet(null), range, "down", {kind: "copy"}, budget());
  expect(result.changes).toEqual([]);
  expect(result.transferRanges).toEqual([{topLeft: {row: 1, col: 0}, bottomRight: {row: 3, col: 1}}]);
  const empty = fillRangeCells(sheet(null), {start: range.start, end: range.start}, "down", {kind: "copy"}, budget());
  expect(empty.transferRanges).toEqual([]);
});
