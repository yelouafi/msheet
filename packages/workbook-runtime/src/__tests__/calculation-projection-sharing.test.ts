import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";

it("keeps the complete projection when a formula edit recalculates equal results", async () => {
  const runtime = new WorkbookRuntime({rows: 1025, cols: 2}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "1"},
      ...Array.from({length: 1024}, (_, i) => ({row: i + 1, col: 0, input: `=A${i + 1}+1`})),
    ]})).status).toBe("committed");
    const previous = runtime.read().state.calculation.cells["sheet-1"];
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 512, col: 0, input: "=(A512)+1"}]});
    expect(result.status).toBe("committed");
    expect(runtime.read().state.calculation.cells["sheet-1"]).toBe(previous);
    expect(runtime.snapshot().cell("sheet-1", {row: 1024, col: 0})?.value).toEqual({kind: "number", value: 1025});
    const after = runtime.snapshot().document();
    if (result.status !== "committed") throw Error("Missing history");
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(after);
    expect(runtime.read().state.calculation.cells["sheet-1"]).toBe(previous);
  } finally {runtime.dispose();}
});
