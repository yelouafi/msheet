import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { createWorkbookRuntime } from "../index";
const sheetId = "sheet-1";
it("searches sparse ranges in row/column and workbook order with immutable matches", async () => {
  const runtime = createWorkbookRuntime({rows: 1000000, cols: 10000}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 4, input: "Alpha"}, {row: 4, col: 1, input: "alpha"}, {row: 999999, col: 9999, input: "other"}]});
  const before = runtime.snapshot();
  expect(before.findCells({query: "alpha"}).map(match => match.address)).toEqual(["E2", "B5"]);
  expect(before.findCells({query: "alpha", searchBy: "columns"}).map(match => match.address)).toEqual(["B5", "E2"]);
  expect(before.findCells({query: "alpha", matchCase: true}).map(match => match.address)).toEqual(["B5"]);
  expect(before.findCells({query: "a*", range: {start: {row: 0, col: 0}, end: {row: 2, col: 5}}}).map(match => match.address)).toEqual(["E2"]);
  await runtime.execute({kind: "sheet.create", name: "Bob's Sheet"});
  const other = runtime.snapshot().sheets[1].id;
  await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 0, col: 0, input: "alpha"}]});
  const found = runtime.snapshot().findCells({query: "alpha", within: "workbook"});
  expect(found.map(match => match.label)).toEqual(["Sheet1!E2", "Sheet1!B5", "'Bob''s Sheet'!A1"]);
  expect(before.findCells({query: "alpha", within: "workbook"})).toHaveLength(2);
  expect(Object.isFrozen(found[0])).toBe(true);
});
it("distinguishes display values from formula input and includes spill values", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=SEQUENCE(2,2)"}, {row: 3, col: 0, input: "0.5"}]});
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 3, col: 0, format: {displayFormat: "0%"}}]});
  const snapshot = runtime.snapshot();
  expect(snapshot.findCells({query: "SEQUENCE", lookIn: "formulas"}).map(match => match.address)).toEqual(["A1"]);
  expect(snapshot.findCells({query: "4", lookIn: "values", matchEntireCell: true}).map(match => match.address)).toEqual(["B2"]);
  expect(snapshot.findCells({query: "50%", lookIn: "values"}).map(match => match.address)).toEqual(["A4"]);
  expect(snapshot.findCells({query: "50%", lookIn: "formulas"})).toEqual([
    {sheetId, sheetName: "Sheet1", row: 3, col: 0, address: "A4", label: "Sheet1!A4", input: "0.5", text: "50%"},
  ]);
});
it("validates query geometry and reports bounded query work without changing snapshots", () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxExpressionSteps: 2}}, () => {}), before = runtime.snapshot();
  expect(() => before.findCells({query: "long"})).toThrow("maxExpressionSteps"); expect(runtime.snapshot()).toBe(before);
  expect(() => before.findCells({query: "", sheetId: "missing"})).toThrow("does not exist");
  expect(() => before.findCells({query: "", range: {start: {row: 0, col: 0}, end: {row: 10, col: 0}}})).toThrow("inside");
  expect(() => before.findCells({query: "", searchBy: "bad" as never})).toThrow("options");
});
