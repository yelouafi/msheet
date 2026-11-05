import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime} from "../index";

it("publishes formula text through numeric consumers without changing canonical pivot references", async () => {
 const runtime = createWorkbookRuntime({rows: 30, cols: 15, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
 const sheetId = "sheet-1";
 try {
  expect(await runtime.execute({kind: "cells.write", sheetId, writes: [
   {row: 0, col: 0, input: "Category"}, {row: 0, col: 1, input: "Amount"},
   {row: 1, col: 0, input: "1E-7"}, {row: 1, col: 1, input: "5"},
   {row: 0, col: 3, input: '=ISNUMBER(SEARCH("E+",1E20))'},
   {row: 1, col: 3, input: '=IMREAL(1E20)'},
   {row: 2, col: 3, input: '=VALUE(1E20&"")'},
   {row: 3, col: 3, input: '=NUMBERVALUE(1E-7)'},
   {row: 4, col: 3, input: '=TEXT(1,0)'},
  ]})).toMatchObject({status: "committed"});
  const snapshot = runtime.snapshot();
  expect([0,1,2,3,4].map(row => snapshot.cell(sheetId, {row, col: 3})?.value)).toEqual([
   true, {kind: "number", value: 1E20}, {kind: "number", value: 1E20}, {kind: "number", value: 1E-7}, "1",
  ]);
  expect(await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 10, col: 5},
   source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["category", "amount"], refreshPolicy: "manual"},
   definition: {rowFieldIds: ["category"], columnFieldIds: [], filters: [], measures: [{id: "amount", sourceFieldId: "amount", caption: "Total", summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
  expect(runtime.snapshot().pivotReports()).toHaveLength(1);
  expect(runtime.snapshot().pivotFormulaReference(sheetId, {row: 11, col: 6}, sheetId))
   .toBe('GETPIVOTDATA("Total",$F$11,"Category",1e-7)');
 } finally {runtime.dispose();}
});
