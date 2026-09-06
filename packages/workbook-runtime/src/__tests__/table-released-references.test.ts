import { expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import { prepareReleasedTableCellReferences } from "../features/table-released-references";
import { prepareTableRowResize } from "../features/table-row-resize";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { createFormulaEnvironment } from "../formula-environment";
import { prepareCalculatedState } from "../prepare-calculated-state";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const table = ownData<SpreadsheetTable>({id: "t", name: "Sales", sheetId: "s", hasHeaders: true,
  range: {start: {row: 0, col: 0}, end: {row: 4, col: 2}}, columns: [{id: "a", name: "Amount", index: 0}, {id: "b", name: "Tax", index: 1}, {id: "c", name: "Result", index: 2}]});
const next = prepareTableRowResize(table, 1, {rows: 100, cols: 10}, budget()).table;

it("converts departing current-row references while keeping table-wide references live", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  const formula = '=SUM([@[Amount]:[Tax]])+Sales[@Amount]+SUM([Amount])+SUM(Sales[Tax])+Other[@Amount]+N("[@Amount]")';
  editor.set(3, 2, {content: {kind: "formula", formula}, format: {bold: true}});
  editor.set(1, 2, {content: {kind: "formula", formula: "=[@Amount]*2"}});
  editor.set(6, 2, {content: {kind: "formula", formula: "=Sales[@Amount]"}});
  const cells = editor.finish().cells;
  const result = prepareReleasedTableCellReferences(table, next, cells, budget());
  expect(readStoredCell(result.cells, 3, 2)).toMatchObject({value: {content: {formula: '=SUM($A4:$B4)+$A4+SUM(Sales[Amount])+SUM(Sales[Tax])+Other[@Amount]+N("[@Amount]")'}, format: {bold: true}}});
  expect(result.changes.map(change => [change.row, change.col])).toEqual([[3, 2]]);
  expect(readStoredCell(result.cells, 1, 2)).toEqual(readStoredCell(cells, 1, 2));
  expect(readStoredCell(result.cells, 6, 2)).toEqual(readStoredCell(cells, 6, 2));
  expect(readStoredCell(cells, 3, 2)).toMatchObject({value: {content: {formula}}});
});

it("handles escaped columns, case-insensitive owners, headers and unresolved row references", () => {
  const source = ownData({...table, columns: [{...table.columns[0], name: "A]#'@"}, ...table.columns.slice(1)]});
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(4, 2, {content: {kind: "formula", formula: "=sALES[@[A']'#'''@]]+SUM([#Headers])+[@Missing]"}});
  const result = prepareReleasedTableCellReferences(source, {...next, columns: source.columns}, editor.finish().cells, budget());
  expect(readStoredCell(result.cells, 4, 2)).toMatchObject({value: {content: {formula: "=$A5+SUM(Sales[#Headers])+#REF!"}}});
});

it("reuses unchanged sources and discards partial rewrites on budget failure", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(2, 2, {content: {kind: "formula", formula: "=[@Amount]"}});
  editor.set(3, 2, {content: {kind: "formula", formula: "=[@Tax]"}});
  const cells = editor.finish().cells;
  expect(prepareReleasedTableCellReferences(table, table, cells, budget()).cells).toBe(cells);
  expect(() => prepareReleasedTableCellReferences(table, next, cells, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("limit");
  expect(readStoredCell(cells, 2, 2)).toMatchObject({value: {content: {formula: "=[@Amount]"}}});
  expect(() => prepareReleasedTableCellReferences(table, {...next, sheetId: "other"}, cells, budget())).toThrow("ownership");
});

it("keeps released row access valid while table-wide dependencies follow the resized body", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 0, col: 1, input: "Result"},
    {row: 1, col: 0, input: "9"}, {row: 2, col: 0, input: "3"}, {row: 3, col: 0, input: "6"},
    {row: 3, col: 1, input: "=[@Amount]+SUM([Amount])"}, {row: 0, col: 4, input: "=B4*2"},
  ]});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  const before = runtime.read().state, source = before.document.tables["table-1"], sheet = before.document.sheets["sheet-1"];
  expect(readStoredCell(before.calculation.cells["sheet-1"], 3, 1)).toMatchObject({value: {value: {value: 24}}});
  const resized = prepareTableRowResize(source, 1, {rows: sheet.gridRows, cols: sheet.gridCols}, budget()).table;
  const rewritten = prepareReleasedTableCellReferences(source, resized, sheet.cells, budget());
  const candidate = ownData({...before, document: {...before.document, tables: {...before.document.tables, [resized.id]: resized},
    sheets: {...before.document.sheets, [sheet.id]: {...sheet, cells: rewritten.cells}}}});
  const result = prepareCalculatedState(candidate, {[sheet.id]: rewritten.changes}, createFormulaEnvironment([aggregates]), resolveCalculationLimits(), new Date(), budget(), true);
  expect(result.status).toBe("prepared"); if (result.status !== "prepared") return;
  expect(readStoredCell(result.state.calculation.cells[sheet.id], 3, 1)).toMatchObject({value: {value: {value: 15}}});
  expect(readStoredCell(result.state.calculation.cells[sheet.id], 0, 4)).toMatchObject({value: {value: {value: 30}}});
  expect(readStoredCell(before.document.sheets[sheet.id].cells, 3, 1)).toMatchObject({value: {content: {formula: "=[@Amount]+SUM([Amount])"}}});
});

it("charges only departing stored cells when resizing a large retained body", () => {
  const source = ownData({...table, range: {...table.range, end: {row: 2000, col: 2}}});
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 1; row <= 2000; row++) editor.set(row, 2, {content: {kind: "formula", formula: "=[@Amount]"}});
  const cells = editor.finish().cells;
  const narrowBudget = () => createCalculationBudget(resolveCalculationLimits({maxCellReads: 2}));
  const grow = prepareTableRowResize(source, 2001, {rows: 3000, cols: 10}, budget()).table;
  const growthBudget = narrowBudget();
  expect(prepareReleasedTableCellReferences(source, grow, cells, growthBudget).cells).toBe(cells);
  expect(growthBudget.remaining("maxCellReads")).toBe(2);
  const shrink = prepareTableRowResize(source, 1998, {rows: 3000, cols: 10}, budget()).table;
  const shrinkBudget = narrowBudget();
  const result = prepareReleasedTableCellReferences(source, shrink, cells, shrinkBudget);
  expect(new Set(result.changes.map(change => change.row))).toEqual(new Set([1999, 2000]));
  expect(shrinkBudget.remaining("maxCellReads")).toBe(0);
  expect(readStoredCell(result.cells, 2000, 2)).toMatchObject({value: {content: {formula: "=$A2001"}}});
  expect(readStoredCell(result.cells, 1998, 2)).toEqual(readStoredCell(cells, 1998, 2));
  expect(readStoredCell(cells, 2000, 2)).toMatchObject({value: {content: {formula: "=[@Amount]"}}});
});

it("prunes retained columns before reading cells during a width shrink", () => {
  const source = ownData({...table, range: {...table.range, end: {row: 2000, col: 2}}});
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 1; row <= 2000; row++) for (let col = 0; col < 3; col++)
    editor.set(row, col, {content: {kind: "formula", formula: "=[@Amount]"}});
  const cells = editor.finish().cells;
  const resized = ownData({...source, range: {...source.range, end: {row: 2000, col: 1}}, columns: source.columns.slice(0, 2)});
  const limited = createCalculationBudget(resolveCalculationLimits({maxCellReads: 2000}));
  const result = prepareReleasedTableCellReferences(source, resized, cells, limited);
  expect(result.changes).toHaveLength(2000);
  expect(result.changes.every(change => change.col === 2)).toBe(true);
  expect(limited.remaining("maxCellReads")).toBe(0);
  expect(readStoredCell(result.cells, 1234, 2)).toMatchObject({value: {content: {formula: "=$A1235"}}});
  expect(readStoredCell(result.cells, 1234, 1)).toEqual(readStoredCell(cells, 1234, 1));
});

it("repairs every departing cell once across simultaneous row and column footprint changes", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 1; row <= 4; row++) for (let col = 0; col < 3; col++)
    editor.set(row, col, {content: {kind: "formula", formula: "=[@Amount]"}});
  const cells = editor.finish().cells;
  // Exercise a contained footprint, overlapping footprint, and disjoint one.
  for (const range of [
    {start: {row: 2, col: 1}, end: {row: 3, col: 1}},
    {start: {row: 2, col: 1}, end: {row: 6, col: 4}},
    {start: {row: 6, col: 4}, end: {row: 8, col: 6}},
  ]) {
    const expected = new Set<string>();
    for (let row = 1; row <= 4; row++) for (let col = 0; col < 3; col++)
      if (row < range.start.row || row > range.end.row || col < range.start.col || col > range.end.col) expected.add(`${row}:${col}`);
    const limited = createCalculationBudget(resolveCalculationLimits({maxCellReads: expected.size}));
    const result = prepareReleasedTableCellReferences(table, {...table, range}, cells, limited);
    expect(new Set(result.changes.map(change => `${change.row}:${change.col}`))).toEqual(expected);
    expect(result.changes).toHaveLength(expected.size);
    expect(limited.remaining("maxCellReads")).toBe(0);
  }
});
