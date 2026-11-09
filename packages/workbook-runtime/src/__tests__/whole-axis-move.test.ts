import {WHOLE_AXIS_END} from "@msheet/core/cell-address";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime} from "../index";

// Excel 16.114.1, probed 2026-11-02 (scripts/excel-probe.mjs `move` of A1:A1048576 and A1:XFD1): when whole
// columns are cut, A:A inside the cut follows it, one wholly inside the overwritten target is #REF!, and a
// same-sheet endpoint inside the cut moves while the range stays ordered (otherwise unchanged).
const options = {rows: 40, cols: 12, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
async function cut(formulas: string[], from: [number, number], to: number, rows = 40) {
  const runtime = createWorkbookRuntime(options, () => {});
  const writes = [..."1234".split("").map((input, col) => ({row: 0, col, input})), ...formulas.map((input, row) => ({row, col: 9, input}))];
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
  const result = await runtime.execute({kind: "range.move", sourceSheetId: "sheet-1", targetSheetId: "sheet-1",
    sourceRange: {start: {row: 0, col: from[0]}, end: {row: rows === 40 ? WHOLE_AXIS_END.row : rows - 1, col: from[1]}}, targetStart: {row: 0, col: to}});
  expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});
  const inputs = formulas.map((_, row) => runtime.snapshot().cell("sheet-1", {row, col: 9})?.input);
  return {runtime, result, inputs};
}

it.each([
  ["whole column A to D", ["=SUM(A:A)", "=SUM($A:$A)", "=SUM(D:D)", "=SUM(A:B)"], [0, 0], 3, ["=SUM(D:D)", "=SUM($D:$D)", "=SUM(#REF!)", "=SUM(A:B)"]],
  ["interior column B to E", ["=SUM(A:C)", "=SUM(B:B)"], [1, 1], 4, ["=SUM(A:C)", "=SUM(E:E)"]],
  ["right edge C to E", ["=SUM(A:C)", "=SUM($A:$C)", "=SUM($C:C)"], [2, 2], 4, ["=SUM(A:E)", "=SUM($A:$E)", "=SUM($E:E)"]],
  ["left edge A to E", ["=SUM(A:C)", "=SUM(A:A)", "=SUM(B:C)"], [0, 0], 4, ["=SUM(A:C)", "=SUM(E:E)", "=SUM(B:C)"]],
  ["two columns A:B to E", ["=SUM(A:C)", "=SUM(A:B)", "=SUM(B:D)"], [0, 1], 4, ["=SUM(A:C)", "=SUM(E:F)", "=SUM(B:D)"]],
  ["onto an inner column C to B", ["=SUM(A:C)", "=SUM(B:B)"], [2, 2], 1, ["=SUM(A:B)", "=SUM(#REF!)"]],
  ["one column right A to B", ["=SUM(A:C)", "=SUM(B:D)", "=SUM(A:A)"], [0, 0], 1, ["=SUM(B:C)", "=SUM(B:D)", "=SUM(B:B)"]],
] as const)("rewrites whole-column references like Excel: %s", async (_, formulas, from, to, expected) => {
  const {runtime, inputs} = await cut([...formulas], [...from], to);
  try { expect(inputs).toEqual(expected); } finally {runtime.dispose();}
});

it("leaves A:A unchanged when the cut does not cover the whole column, and undo restores the version", async () => {
  const partial = await cut(["=SUM(A:A)"], [0, 0], 3, 39);
  try { expect(partial.inputs).toEqual(["=SUM(A:A)"]); } finally {partial.runtime.dispose();}
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "5"}, {row: 0, col: 9, input: "=SUM(A:A)"}]});
    await runtime.execute({kind: "name.setFormula", name: "Col", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=Sheet1!$A:$A"});
    await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {
      ranges: [{start: {row: 0, col: 9}, end: {row: 0, col: 9}}], condition: {type: "formula", formula: "=SUM($A:$A)>0"}, format: {bold: true}}});
    const before = runtime.snapshot().document();
    const moved = await runtime.execute({kind: "range.move", sourceSheetId: "sheet-1", targetSheetId: "sheet-1",
      sourceRange: {start: {row: 0, col: 0}, end: {row: WHOLE_AXIS_END.row, col: 0}}, targetStart: {row: 0, col: 3}});
    if (moved.status !== "committed") throw Error(JSON.stringify(moved));
    const document = runtime.snapshot().document();
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 9})).toMatchObject({input: "=SUM(D:D)", value: {kind: "number", value: 5}});
    expect(Object.values(document.namedRanges)[0].refersTo).toBe("=Sheet1!$D:$D");
    expect(JSON.stringify(document.sheets["sheet-1"].conditionalFormats)).toContain("=SUM($D:$D)>0");
    await runtime.restore(moved.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});

it("rewrites whole rows like Excel when whole rows are cut", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}, {row: 0, col: 1, input: "2"},
      {row: 9, col: 0, input: "=SUM(1:1)"}, {row: 10, col: 0, input: "=SUM(3:3)"}]});
    const result = await runtime.execute({kind: "range.move", sourceSheetId: "sheet-1", targetSheetId: "sheet-1",
      sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: WHOLE_AXIS_END.col}}, targetStart: {row: 2, col: 0}});
    expect(result.status).toBe("committed");
    expect([9, 10].map(row => runtime.snapshot().cell("sheet-1", {row, col: 0})?.input)).toEqual(["=SUM(3:3)", "=SUM(#REF!)"]);
  } finally {runtime.dispose();}
});
