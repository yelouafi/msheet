import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";

it("fills a sheet with no tables while preserving tables elsewhere and exact history", async () => {
  const runtime = createWorkbookRuntime({rows: 1000, cols: 5}, () => {});
  try {
    await runtime.execute({kind: "sheet.create", name: "Tables"});
    await runtime.execute({kind: "table.create", sheetId: "sheet-2", name: "Other",
      start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=B1+1"}]});
    const before = runtime.snapshot(), document = before.document();
    expect(Object.keys(before.tables)).toHaveLength(1);
    const result = await runtime.execute({kind: "range.fill", sheetId: "sheet-1",
      range: {start: {row: 0, col: 0}, end: {row: 999, col: 0}}, options: {kind: "copy", direction: "down"}});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot().document();
    expect(runtime.snapshot().tables).toEqual(before.tables);
    expect(runtime.snapshot().cell("sheet-1", {row: 999, col: 0})?.value).toEqual({kind: "number", value: 1});
    expect(runtime.snapshot().cell("sheet-1", {row: 999, col: 0})?.input).toBe("=B1000+1");
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(document);
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
