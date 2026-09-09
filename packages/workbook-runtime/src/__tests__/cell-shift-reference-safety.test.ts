import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
async function fixture(formula: string) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "sheet.rename", sheetId, name: "Target Sheet"});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: formula}, {row: 4, col: 4, input: "7"}]})).status).toBe("committed");
  return runtime;
}
async function exercise(formula: string, operation: "insert" | "delete", count: number, rejected: boolean) {
  const runtime = await fixture(formula);
  try {
    const before = runtime.snapshot();
    let publications = 0;
    runtime.subscribe(() => publications++);
    const result = await runtime.execute({kind: "range.shiftCells", sheetId, axis: "row", operation,
      range: {start: {row: 4, col: 4}, end: {row: 4 + count - 1, col: 4}}});
    if (rejected) {
      expect(result).toMatchObject({status: "rejected", code: "invalidCellShift"});
      expect(runtime.snapshot()).toBe(before);
      expect(publications).toBe(0);
    } else {
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected cell shift");
      expect(publications).toBe(1);
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    }
  } finally {runtime.dispose();}
}
it.each([
  "=SUM('Target Sheet'!E20:'TARGET SHEET'!E19)",
  "=SUM('target sheet'!E19:'Target Sheet'!E20)",
])("rejects insertion that invalidates a repeated-qualified boundary range: %s", async formula => {
  await exercise(formula, "insert", 2, true);
});
it("permits insertion with a pre-existing error and mixed-sheet range", async () => {
  await exercise("=#REF!+SUM('Target Sheet'!E20:Other!E20)", "insert", 1, false);
});
it.each([
  "=SUM('Target Sheet'!D5:F7)",
  "=SUM('Target Sheet'!D5:'TARGET SHEET'!F7)",
  "=SUM('target sheet'!F7:'Target Sheet'!D5)",
  "=SUM(D5:F7)",
])("rejects deletion through part of a formula range: %s", async formula => {
  await exercise(formula, "delete", 1, true);
});
it.each([
  "=SUM('Target Sheet'!E5:E7)",
  "=SUM('Target Sheet'!D5:D7)",
  "=SUM('Target Sheet'!D1:F4)",
  "=#REF!",
  "=SUM('Target Sheet'!D5:Other!F7)",
])("permits exact, unaffected or already invalid deletion references: %s", async formula => {
  await exercise(formula, "delete", 1, false);
});

it("does not block deletion when the affected formula owner is itself removed", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 4, col: 4, input: "=SUM(D6:F7)"}, {row: 5, col: 4, input: "7"},
    ]})).status).toBe("committed");
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "range.shiftCells", sheetId, axis: "row", operation: "delete",
      range: {start: {row: 4, col: 4}, end: {row: 4, col: 4}}});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected owner deletion");
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 4})?.value).toEqual({kind: "number", value: 7});
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});
