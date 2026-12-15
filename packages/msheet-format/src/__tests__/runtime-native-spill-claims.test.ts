import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";

// A native save carries the spills that were showing, and that is what decides which of two colliding spills shows
// when the file is opened (owner decision Q1): A2 ={1,2} was entered first and keeps B2, so B1 ={10;20} is #SPILL!,
// although B1 is the upper-left anchor that a recomputation without the saved spills would favour.
it("round-trips the spill that holds a contested cell and loads it as the winner", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 6}, error => {throw error;});
  try {
    for (const [row, col, input] of [[1, 0, "={1,2}"], [0, 1, "={10;20}"]] as const)
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col, input}]})).status).toBe("committed");
    const adapter = new RuntimeMsheetFormatAdapter({}), document = runtime.snapshot().document();
    const exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]);
    expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(document);
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const snapshot = loaded.runtime.snapshot();
      expect([[1, 0], [1, 1], [0, 1], [0, 0]].map(([row, col]) => snapshot.cell("sheet-1", {row, col})?.value)).toEqual([
        {kind: "number", value: 1}, {kind: "number", value: 2}, {kind: "error", type: "#SPILL!"}, undefined]);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
