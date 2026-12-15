import { expect, it } from "vitest";
import type {SpreadsheetTableTotalFunction} from "@msheet/core/types";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { prepareTableColumnTotal, prepareTableTotalCells, type TableTotalDefinition } from "../features/table-totals";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import { createCommandBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { AuthoredCell } from "../model/workbook";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { createFormulaEnvironment } from "../formula-environment";
import { prepareCalculatedState } from "../prepare-calculated-state";

const budget = () => createCommandBudget(resolveCalculationLimits());
const table = ownData<SpreadsheetTable>({id: "t", name: "Sales", sheetId: "s", hasHeaders: true, showTotals: true,
  range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, columns: [{id: "a", index: 0, name: "Label"}, {id: "b", index: 1, name: "A]#'@"}]});

it("prepares each supported aggregate with an escaped explicit table reference and preserves cell formatting", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(3, 1, {content: {kind: "literal", input: "old", value: "old"}, format: {bgColor: "#ff0000"}});
  const cells = editor.finish().cells;
  const functions: [Exclude<SpreadsheetTableTotalFunction, "none">, number][] = [["average", 101], ["count", 103], ["countNums", 102], ["max", 104], ["min", 105], ["stdDev", 107], ["sum", 109], ["var", 110]];
  for (const [fn, number] of functions) {
    const defined = prepareTableColumnTotal(table, "b", {kind: "aggregate", function: fn});
    const result = prepareTableTotalCells(defined, cells, budget());
    expect(readStoredCell(result.cells, 3, 1)).toMatchObject({value: {content: {formula: `=SUBTOTAL(${number},Sales[A']'#'''@])`}, format: {bgColor: "#ff0000"}}});
    expect(readStoredCell(result.cells, 3, 0)).toMatchObject({value: {content: {input: "Total"}}});
    expect(prepareTableTotalCells(defined, result.cells, budget()).changes).toEqual([]);
    expect(prepareTableColumnTotal(defined, "b", {kind: "aggregate", function: fn})).toBe(defined);
  }
  expect(table.columns[1].total).toBeUndefined();
  expect(readStoredCell(cells, 3, 1)).toMatchObject({value: {content: {input: "old"}}});
});

it("uses custom totals and clears only content when an aggregate definition is removed", () => {
  const defined = prepareTableColumnTotal(table, "b", {kind: "formula", formula: " =SUM(Sales[Label])*2 "});
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(3, 1, {content: {kind: "literal", input: "old", value: "old"}, format: {bold: true}});
  const result = prepareTableTotalCells(defined, editor.finish().cells, budget());
  expect(readStoredCell(result.cells, 3, 1)).toMatchObject({value: {content: {formula: "=SUM(Sales[Label])*2"}, format: {bold: true}}});
  const removed = prepareTableColumnTotal(defined, "b", {kind: "none"});
  const cleared = prepareTableTotalCells(removed, result.cells, budget());
  expect(readStoredCell(cleared.cells, 3, 1)).toMatchObject({value: {content: {input: "", value: null}, format: {bold: true}}});
  expect(removed.columns[1].total).toBeUndefined();
  expect(removed.columns[0]).toBe(table.columns[0]);
});

it("retains definitions while hidden or empty and materializes them when a data body exists", () => {
  const defined = prepareTableColumnTotal(table, "b", {kind: "aggregate", function: "sum"});
  expect(prepareTableTotalCells({...defined, showTotals: false}, null, budget()).changes).toEqual([]);
  const empty = {...defined, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}};
  const cells = prepareTableTotalCells(empty, null, budget()).cells;
  expect(readStoredCell(cells, 1, 0)).toMatchObject({value: {content: {input: "Total"}}});
  expect(readStoredCell(cells, 1, 1)).toEqual({present: false});
  expect(prepareTableTotalCells(defined, null, budget()).changes.some(change => change.row === 3 && change.col === 1)).toBe(true);
});

it("rejects malformed definitions, geometry and late budget failure without altering source data", () => {
  expect(() => prepareTableColumnTotal(table, "missing", {kind: "none"})).toThrow("column");
  for (const definition of [{kind: "formula", formula: "= "}, {kind: "aggregate", function: "constructor"}, {kind: "unknown"}])
    expect(() => prepareTableColumnTotal(table, "b", definition as TableTotalDefinition)).toThrow();
  const bad = {...table, columns: [table.columns[0], {...table.columns[1], index: 0}]};
  expect(() => prepareTableTotalCells(bad, null, budget())).toThrow("geometry");
  const defined = prepareTableColumnTotal(table, "b", {kind: "aggregate", function: "sum"});
  expect(() => prepareTableTotalCells(defined, null, createCommandBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("limit");
  expect(table.columns[1].total).toBeUndefined();
});

it("evaluates generated totals through structured references and respects manually hidden body rows", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Label"}, {row: 0, col: 1, input: "A]#'@"},
    {row: 1, col: 1, input: "9"}, {row: 2, col: 1, input: "3"}, {row: 3, col: 1, input: "6"},
    {row: 0, col: 4, input: "=B5*2"},
  ]});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: "sheet-1", axis: "row", writes: [{index: 2, hidden: true}]});
  const before = runtime.read().state, original = before.document.tables["table-1"];
  const defined = prepareTableColumnTotal({...original, showTotals: true, range: {...original.range, end: {row: 4, col: 1}}}, "column_2", {kind: "aggregate", function: "sum"});
  const totals = prepareTableTotalCells(defined, before.document.sheets["sheet-1"].cells, budget());
  const candidate = ownData({...before, document: {...before.document, tables: {...before.document.tables, [defined.id]: defined},
    sheets: {...before.document.sheets, "sheet-1": {...before.document.sheets["sheet-1"], cells: totals.cells}}}});
  const result = prepareCalculatedState(candidate, {"sheet-1": totals.changes}, createFormulaEnvironment([aggregates]), resolveCalculationLimits(), budget(), true);
  expect(result.status).toBe("prepared"); if (result.status !== "prepared") return;
  expect(readStoredCell(result.state.calculation.cells["sheet-1"], 4, 1)).toMatchObject({value: {value: {value: 15}}});
  expect(readStoredCell(result.state.calculation.cells["sheet-1"], 0, 4)).toMatchObject({value: {value: {value: 30}}});
  expect(before.document.tables["table-1"].showTotals).toBeUndefined();
});
