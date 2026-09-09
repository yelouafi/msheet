import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
const options = {rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};

it.each([
  {operation: "insert" as const, count: 2, refersTo: "=SUM(Sheet1!$E$19:$E$20)"},
  {operation: "delete" as const, count: 1, refersTo: "=SUM(Sheet1!$D$5:$F$7)"},
])("rejects $operation that corrupts an unused absolute formula name", async ({operation, count, refersTo}) => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    expect((await runtime.execute({kind: "name.setFormula", name: "SavedTotal", sheetId,
      baseCell: {row: 0, col: 0}, refersTo})).status).toBe("committed");
    const before = runtime.snapshot();
    let publications = 0; runtime.subscribe(() => publications++);
    expect(await runtime.execute({kind: "range.shiftCells", sheetId, axis: "row", operation,
      range: {start: {row: 4, col: 4}, end: {row: 4 + count - 1, col: 4}}})).toMatchObject({status: "rejected", code: "invalidCellShift"});
    expect(runtime.snapshot()).toBe(before);
    expect(publications).toBe(0);
  } finally {runtime.dispose();}
});

it("retains a safely shifted unused absolute name through history and reload before first use", async () => {
  const runtime = createWorkbookRuntime(options, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 4, input: "7"}]});
    expect((await runtime.execute({kind: "name.setFormula", name: "SavedTotal", sheetId,
      baseCell: {row: 0, col: 0}, refersTo: "=Sheet1!$E$5"})).status).toBe("committed");
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "range.shiftCells", sheetId, axis: "row", operation: "insert",
      range: {start: {row: 4, col: 4}, end: {row: 4, col: 4}}});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected safe shift");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), options, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=SavedTotal"}]})).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
