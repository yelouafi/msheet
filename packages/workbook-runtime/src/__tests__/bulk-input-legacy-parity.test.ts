import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it("applies bulk cell writes through the workbook parser", async () => {
  const sheetId = "sheet-1", runtime = createWorkbookRuntime({rows: 20, cols: 10,
    settings: {locale: "en-US", decimalSeparator: ",", thousandsSeparator: "."}}, () => {});
  const range = (row: number) => ({start: {row, col: 0}, end: {row, col: 0}});
  const checkLoaded = (current: ReturnType<typeof createWorkbookRuntime>, cleared: boolean) => {
    const cell = (row: number, col = 0) => current.snapshot().cell(sheetId, {row, col});
    expect(cell(0)?.format).toEqual({bold: true});
    expect(cell(0)?.value).toEqual(cleared ? null : {kind: "number", value: 1234.5});
    expect(cell(0, 1)?.value).toEqual({kind: "number", value: cleared ? 1 : 1235.5});
    if (cleared) {
      expect(cell(0)?.input).toBe("");
      expect(cell(1)).toBeUndefined();
    } else {
      expect(cell(1)).toMatchObject({input: "", value: null});
      expect(cell(1)?.format).toEqual({italic: true});
    }
  };
  async function commit(command: WorkbookCommand, cleared: boolean) {
    const before = runtime.snapshot().document();
    let publications = 0;
    const unsubscribe = runtime.subscribe(() => publications++);
    const result = await runtime.execute(command);
    unsubscribe();
    expect(result.status).toBe("committed"); expect(publications).toBe(1);
    if (result.status !== "committed") throw new Error("Expected bulk edit");
    checkLoaded(runtime, cleared);
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    checkLoaded(runtime, cleared);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected bulk reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(after); checkLoaded(loaded.runtime, cleared);}
    finally {loaded.runtime.dispose();}
  }
  try {
    await commit({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1.234,5"}, {row: 0, col: 1, input: "=A1+1"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}, {row: 1, col: 0, format: {italic: true}}]},
    ]}, false);
    await commit({kind: "workbook.batch", commands: [
      {kind: "cells.clearContent", sheetId, ranges: [range(0)]},
      {kind: "cells.clearAll", sheetId, ranges: [range(1)]},
    ]}, true);
  } finally {runtime.dispose();}
});
