import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1", tableId = "table-1";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Derived"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"},
  ]});
  await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  return runtime;
}
it("grows a destination table while moving values, formulas and external references in one commit", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 3, input: "4"}, {row: 0, col: 4, input: "=D1*2"}, {row: 6, col: 6, input: "=D1"},
    ]});
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    const result = await runtime.execute({kind: "range.move", sourceSheetId: sheetId, sourceRange: {start: {row: 0, col: 3}, end: {row: 0, col: 4}}, targetSheetId: sheetId, targetStart: {row: 3, col: 0}});
    expect(result.status).toBe("committed"); expect(publications).toBe(1);
    expect(runtime.snapshot().tables[tableId].range.end).toEqual({row: 3, col: 1});
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBe("=A2*2");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 4});
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 6})?.input).toBe("=A4");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.input ?? "").toBe("");
    if (result.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("releases a calculated template when cut literals replace all of its rows", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "=A2*2"});
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "7"}, {row: 1, col: 4, input: "8"}]});
    expect((await runtime.execute({kind: "range.move", sourceSheetId: sheetId, sourceRange: {start: {row: 0, col: 4}, end: {row: 1, col: 4}}, targetSheetId: sheetId, targetStart: {row: 1, col: 1}})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.value).toEqual({kind: "number", value: 8});
  } finally {runtime.dispose();}
});
it("keeps rejecting table source cuts without changing the destination", async () => {
  const runtime = await fixture();
  try {
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "range.move", sourceSheetId: sheetId, sourceRange: {start: {row: 1, col: 0}, end: {row: 1, col: 0}}, targetSheetId: sheetId, targetStart: {row: 5, col: 4}})).toMatchObject({status: "rejected", code: "invalidRangeMove"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
