import { expect, it, vi } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime } from "@msheet/workbook-runtime";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";

const options = {rows: 20, cols: 15, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
async function fixture() {
  const runtime = createWorkbookRuntime(options, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
    {row: 10, col: 0, input: "=SUM(A2:A3)"}, {row: 11, col: 0, input: "=RAND()"},
  ]});
  await runtime.execute({kind: "pivot.create", name: "Summary", sheetId: "sheet-1", anchor: {row: 0, col: 5},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "19"}]});
  return runtime;
}

it("loads through a frozen public facade with exact retained results and isolated input ownership", async () => {
  const original = await fixture(), before = original.snapshot(), input = JSON.parse(JSON.stringify(before.document())), reporter = vi.fn();
  const loaded = loadWorkbookRuntime(input, options, reporter);
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(Object.isFrozen(loaded)).toBe(true); expect(Object.isFrozen(loaded.runtime)).toBe(true);
  expect(Object.keys(loaded.runtime).sort()).toEqual(["attachRowHeightResolver", "cancelPendingCommands", "checkCellShift", "composeHistory", "dispose", "execute", "pendingCommandCount", "refreshRowHeights", "restore", "restoreWithRowHeightRefresh", "setFormulaFunctionPacks", "snapshot", "submit", "subscribe", "subscribePendingCommands"]);
  expect(loaded.runtime.snapshot().document()).toEqual(before.document());
  expect(loaded.runtime.snapshot()).toBe(loaded.runtime.snapshot());
  input.sheets["sheet-1"].name = "Mutated";
  expect(loaded.runtime.snapshot().document().sheets["sheet-1"].name).toBe("Sheet1");
  expect(original.snapshot()).toBe(before); expect(reporter).not.toHaveBeenCalled();
});

it("starts fresh local history and supports commands, observer errors and exact undo/redo", async () => {
  const original = await fixture(), previous = await original.execute({kind: "sheet.create", name: "Second"});
  if (previous.status !== "committed") throw new Error("Expected original commit");
  const reporter = vi.fn(), loaded = loadWorkbookRuntime(original.snapshot().document(), options, reporter);
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  const runtime = loaded.runtime, initial = runtime.snapshot();
  expect((await runtime.restore(previous.commit.history, "undo")).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(initial);
  const observerError = new Error("Observer failure"), observed: unknown[] = [];
  runtime.subscribe(commit => {observed.push(commit.after); throw observerError;});
  const command = await runtime.execute({kind: "sheet.create", name: "Third"});
  expect(command.status).toBe("committed"); expect(observed).toEqual([runtime.snapshot()]);
  expect(reporter).toHaveBeenCalledWith(observerError);
  expect(runtime.snapshot().document().sheets["sheet-3"].name).toBe("Third");
  if (command.status !== "committed") throw new Error("Expected loaded commit");
  const after = runtime.snapshot().document();
  await runtime.restore(command.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(initial.document());
  await runtime.restore(command.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

it("returns frozen rejections without a runtime for invalid documents and exhausted budgets", async () => {
  const original = await fixture(), before = original.snapshot(), reporter = vi.fn();
  const corrupted = JSON.parse(JSON.stringify(before.document())); delete corrupted.results;
  const getter = vi.fn(), accessor = {...before.document()}; Object.defineProperty(accessor, "results", {get: getter});
  for (const input of [null, corrupted, accessor]) {
    const result = loadWorkbookRuntime(input, options, reporter);
    expect(result).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(result).not.toHaveProperty("runtime"); expect(Object.isFrozen(result)).toBe(true);
  }
  const limited = loadWorkbookRuntime(before.document(), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxCellReads: 1}}, reporter);
  expect(limited).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(limited).not.toHaveProperty("runtime"); expect(getter).not.toHaveBeenCalled();
  expect(reporter).not.toHaveBeenCalled(); expect(original.snapshot()).toBe(before);
});

it("keeps host configuration outside persisted data and requires the observer reporter", () => {
  const document = createWorkbookRuntime({}, () => {}).snapshot().document();
  expect(loadWorkbookRuntime(document, {}, () => {}).status).toBe("loaded");
  expect(loadWorkbookRuntime({...document, calculationLimits: {maxCellReads: 999999}}, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  expect(() => loadWorkbookRuntime(document, {}, null as never)).toThrow("observer error reporter");
});
