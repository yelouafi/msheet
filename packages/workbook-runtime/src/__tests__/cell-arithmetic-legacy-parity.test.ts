import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("applies all four numeric operations through captured range paste", async () => {
  for (const [operation, expected] of [["add", 14], ["subtract", 6], ["multiply", 40], ["divide", 2.5]] as const) {
    await checkArithmetic("10", "4", operation, {kind: "number", value: expected});
  }
});

it("coerces absent operands to zero and publishes division and text errors", async () => {
  await checkArithmetic(undefined, "4", "add", {kind: "number", value: 4});
  await checkArithmetic("4", undefined, "divide", {kind: "error", type: "#DIV/0!"});
  await checkArithmetic("text", "4", "add", {kind: "error", type: "#VALUE!"});
});

async function checkArithmetic(destination: string | undefined, source: string | undefined,
  operation: "add" | "subtract" | "multiply" | "divide", expected: object) {
  const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {}), sheetId = "sheet-1";
  const sourceRange = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
  const targetRange = {start: {row: 1, col: 0}, end: {row: 1, col: 0}};
  try {
    for (const [row, input] of [source, destination].entries()) {
      if (input !== undefined) expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]})).status).toBe("committed");
    }
    const before = runtime.snapshot().document();
    const captured = runtime.snapshot().captureRange(sheetId, sourceRange);
    let publications = 0;
    runtime.subscribe(() => publications++);
    const result = await runtime.execute({kind: "range.pasteSpecial", sources: [captured], targetSheetId: sheetId,
      targetRange, options: {mode: "values", operation, skipBlanks: false, transpose: false}});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected arithmetic paste");
    expect(publications).toBe(1);
    expect(runtime.snapshot().cell(sheetId, targetRange.start)?.value).toMatchObject(expected);
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected arithmetic result reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      expect(loaded.runtime.snapshot().cell(sheetId, targetRange.start)?.value).toMatchObject(expected);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
}
