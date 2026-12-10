import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it("recalculates SUBTOTAL when range filters and color filters update visibility", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: [aggregates]}, () => {}), sheetId = "sheet-1";
  const target = {kind: "range" as const, sheetId}, range = {start: {row: 0, col: 0}, end: {row: 3, col: 1}};
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot().document(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected filter/subtotal edit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: [aggregates]}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected subtotal reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value);
      expect(loaded.runtime.snapshot().sheet(sheetId).filteredRows).toEqual(runtime.snapshot().sheet(sheetId).filteredRows);
    } finally {loaded.runtime.dispose();}
  }
  const subtotal = (value: number) => expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value});
  try {
    for (const [row, values] of [["Status", "Amount"], ["Keep", "10"], ["Drop", "20"], ["Keep", "30"]].entries())
      for (const [col, input] of values.entries()) await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "=SUBTOTAL(9,B2:B4)"}]}); subtotal(60);
    await commit({kind: "filter.set", target, range, hasHeaders: true, criteria: {0: {type: "equals", value: "Keep"}}});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true}); subtotal(40);
    await commit({kind: "filter.set", target, range, hasHeaders: true, criteria: {0: {type: "color", target: "bgColor", color: "#34A853"}}}); subtotal(0);
    await commit({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {bgColor: "#34A853"}}]});
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({1: true, 2: true, 3: true}); subtotal(0);
    await commit({kind: "filter.remove", target}); subtotal(60);
  } finally {runtime.dispose();}
});
