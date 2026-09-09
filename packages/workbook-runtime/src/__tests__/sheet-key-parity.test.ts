import {expect, it} from "vitest";
import {parseSheetCellKey, sheetCellKey} from "@msheet/core/cell-address";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const home = "sheet-1", source = "sheet-2", options = {rows: 10, cols: 5, formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
async function fixture(name = "Q1!Report") {
  const runtime = createWorkbookRuntime(options, () => {});
  expect((await runtime.execute({kind: "sheet.create", name})).status).toBe("committed");
  return runtime;
}
async function write(runtime: WorkbookRuntime, sheetId: string, row: number, col: number, input: string) {
  const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected write");
  return result.commit;
}
const value = (runtime: WorkbookRuntime, sheetId = home, row = 0, col = 0) => runtime.snapshot().cell(sheetId, {row, col})?.value;

it("round-trips ordinary shared sheet-cell keys", () => {
  expect(parseSheetCellKey(sheetCellKey("s1", 4, 2))).toEqual(["s1", "4,2"]);
});
it("decodes the last separator when shared sheet-cell keys contain exclamation marks", () => {
  expect(parseSheetCellKey("Q1!Report!0,0")).toEqual(["Q1!Report", "0,0"]);
  expect(parseSheetCellKey(sheetCellKey("a!b!c", 12, 7))).toEqual(["a!b!c", "12,7"]);
});
it("keeps a shared key without a separator unresolvable", () => {
  expect(parseSheetCellKey("0,0")).toEqual(["0,0", ""]);
});

it("keeps recalculating a cross-sheet reference whose sheet name contains an exclamation mark", async () => {
  const runtime = await fixture();
  try {
    await write(runtime, source, 0, 0, "10");
    await write(runtime, home, 0, 0, "='Q1!Report'!A1*2");
    expect(value(runtime)).toEqual({kind: "number", value: 20});
    await write(runtime, source, 0, 0, "50");
    expect(value(runtime)).toEqual({kind: "number", value: 100});
    const before = runtime.snapshot().document();
    const commit = await write(runtime, source, 0, 0, "1");
    expect(value(runtime)).toEqual({kind: "number", value: 2});
    const after = runtime.snapshot().document();
    await runtime.restore(commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it("invalidates a range reference on an exclamation-mark sheet after a source edit", async () => {
  const runtime = await fixture("A!B");
  try {
    for (let row = 0; row < 3; row++) await write(runtime, source, row, 0, String(row + 1));
    await write(runtime, home, 0, 0, "=SUM('A!B'!A1:A3)");
    expect(value(runtime)).toEqual({kind: "number", value: 6});
    await write(runtime, source, 1, 0, "20");
    expect(value(runtime)).toEqual({kind: "number", value: 24});
  } finally {runtime.dispose();}
});

it("propagates through a qualified chain within and across an exclamation-mark sheet", async () => {
  const runtime = await fixture();
  try {
    await write(runtime, source, 0, 0, "5");
    await write(runtime, source, 1, 0, "='Q1!Report'!A1+1");
    await write(runtime, home, 0, 0, "='Q1!Report'!A2*10");
    expect(value(runtime)).toEqual({kind: "number", value: 60});
    await write(runtime, source, 0, 0, "9");
    expect(value(runtime, source, 1)).toEqual({kind: "number", value: 10});
    expect(value(runtime)).toEqual({kind: "number", value: 100});
  } finally {runtime.dispose();}
});

it("keeps dependencies valid when renaming into and out of an exclamation-mark name", async () => {
  const runtime = await fixture("Plain");
  try {
    await write(runtime, source, 0, 0, "10");
    await write(runtime, home, 0, 0, "=Plain!A1*2");
    expect(value(runtime)).toEqual({kind: "number", value: 20});
    expect((await runtime.execute({kind: "sheet.rename", sheetId: source, name: "Q1!Report"})).status).toBe("committed");
    await write(runtime, source, 0, 0, "30");
    expect(value(runtime)).toEqual({kind: "number", value: 60});
    expect((await runtime.execute({kind: "sheet.rename", sheetId: source, name: "Plain"})).status).toBe("committed");
    await write(runtime, source, 0, 0, "50");
    expect(value(runtime)).toEqual({kind: "number", value: 100});
  } finally {runtime.dispose();}
});

it("invalidates a dependent when a spill on an exclamation-mark sheet shrinks", async () => {
  const runtime = await fixture();
  try {
    await write(runtime, source, 0, 0, "3");
    await write(runtime, source, 0, 2, "=SEQUENCE(A1)");
    await write(runtime, home, 0, 0, "='Q1!Report'!C3*10");
    expect(value(runtime)).toEqual({kind: "number", value: 30});
    await write(runtime, source, 0, 0, "1");
    expect(value(runtime)).toEqual({kind: "number", value: 0});
    expect(value(runtime, source, 2, 2) ?? null).toBeNull();
  } finally {runtime.dispose();}
});

it("rebuilds exclamation-mark sheet dependencies through JSON loading and later edits", async () => {
  const original = await fixture();
  await write(original, source, 0, 0, "10");
  await write(original, home, 0, 0, "='Q1!Report'!A1*2");
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(original.snapshot().document())), options, () => {});
  original.dispose();
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  try {
    expect(value(loaded.runtime)).toEqual({kind: "number", value: 20});
    await write(loaded.runtime, source, 0, 0, "50");
    expect(value(loaded.runtime)).toEqual({kind: "number", value: 100});
  } finally {loaded.runtime.dispose();}
});
