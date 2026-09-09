import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

const sheetId = "sheet-1";
const write = (input: string, col = 0): WorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row: 0, col, input}]});

it("parses percent literals into fractional values and infers optional percent formatting", async () => {
  await checkCommands([write("20%"), write("20.5%", 1)], runtime => {
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toMatchObject({value: {kind: "number", value: 0.2}, format: {displayFormat: "0%", displayFormatSource: "auto"}});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})).toMatchObject({value: {kind: "number", value: 0.205}, format: {displayFormat: "0.#%", displayFormatSource: "auto"}});
  });
});

it("clears auto-inferred percent formatting when later edits are not percents", async () => {
  await checkCommands([write("20%"), write("20")], runtime => {
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 20});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format).toBeUndefined();
  });
});

it("preserves explicit display formats when percent text is parsed as a number", async () => {
  await checkCommands([{kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {displayFormat: "0.00%"}}]}, write("20%")], runtime => {
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 0.2});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.format).toEqual({displayFormat: "0.00%"});
  });
});

async function checkCommands(commands: WorkbookCommand[], check: (runtime: ReturnType<typeof createWorkbookRuntime>) => void) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    for (const command of commands) {
      const before = runtime.snapshot().document(), result = await runtime.execute(command);
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected percent edit");
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    }
    check(runtime);
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected percent reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(document); check(loaded.runtime);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
}
