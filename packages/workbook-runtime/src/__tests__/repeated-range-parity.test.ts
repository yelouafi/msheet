import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand} from "../index";
import {CellShift} from "../internal/cell-shift";
import {rewriteCellShiftFormulaReferences} from "../features/cell-shift-formula-references";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const shift = new CellShift("insert", "row", 20, 4, 1, 4, 4);
const rewrite = (formula: string, host = "Observer") => rewriteCellShiftFormulaReferences(formula, host, "Target Sheet", shift,
  createCalculationBudget(resolveCalculationLimits()));

it("expands repeated quoted case-variant endpoints as one partial-lane range", () => {
  expect(rewrite("=SUM('Target Sheet'!D5:'TARGET SHEET'!F7)"))
    .toBe("=SUM('Target Sheet'!D5:'TARGET SHEET'!F8)");
});
it("preserves reversed endpoint direction and qualifier spelling during partial-lane expansion", () => {
  expect(rewrite("=SUM('target sheet'!F7:'Target Sheet'!D5)"))
    .toBe("=SUM('target sheet'!F8:'Target Sheet'!D5)");
});
it.each([
  "=SUM('Target Sheet'!D5:Other!F7)",
  "=SUM(Other!D5:'Target Sheet'!F7)",
  "=SUM(D5:Other!F7)",
])("keeps a mixed-sheet range unchanged during a partial-lane insertion: %s", formula => {
  expect(rewrite(formula, "Target Sheet")).toBe(formula);
});

it.each(["sheet.spliceAxis", "range.shiftCells"] as const)("%s preserves mixed-sheet ranges and updates neighboring valid references atomically", async kind => {
  const options = {rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
  const runtime = createWorkbookRuntime(options, () => {}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "sheet.rename", sheetId, name: "Target Sheet"})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.create", name: "Other"})).status).toBe("committed");
    const formulas = ["=SUM('Target Sheet'!D5:Other!F7)", "=SUM(Other!D5:'Target Sheet'!F7)", "=SUM(D5:Other!F7)"];
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 4, col: 4, input: "7"}, ...formulas.map((formula, col) => ({row: 0, col, input: formula + "+'Target Sheet'!E5"})),
    ]})).status).toBe("committed");
    const before = runtime.snapshot(), seen: unknown[] = [];
    const stop = runtime.subscribe(commit => {seen.push(commit.after);});
    const command: SingleWorkbookCommand = kind === "sheet.spliceAxis"
      ? {kind, sheetId, axis: "row", operation: "insert", index: 4, count: 1}
      : {kind, sheetId, axis: "row", operation: "insert", range: {start: {row: 4, col: 4}, end: {row: 4, col: 4}}};
    const result = await runtime.execute(command); stop();
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected structural command");
    const after = runtime.snapshot();
    expect(seen).toEqual([after]);
    expect(after.cell(sheetId, {row: 5, col: 4})?.value).toEqual({kind: "number", value: 7});
    expect(after.cell(sheetId, {row: 4, col: 4})).toBeUndefined();
    for (let col = 0; col < formulas.length; col++) {
      expect(after.cell(sheetId, {row: 0, col})?.input).toBe(formulas[col] + "+'Target Sheet'!E6");
      expect(after.cell(sheetId, {row: 0, col})?.value).toEqual(before.cell(sheetId, {row: 0, col})?.value);
    }
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), options, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      expect(loaded.runtime.snapshot().document()).toEqual(after.document());
      loaded.runtime.dispose();
    }
  } finally {runtime.dispose();}
});
