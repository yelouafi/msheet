import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

it("round-trips centre-across native bytes losslessly, distinct from centre and including formatted empty cells", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, error => {throw error;});
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Title"}]});
    expect((await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, format: {align: "centerAcrossSelection"}}, {row: 0, col: 1, format: {align: "centerAcrossSelection"}},
      {row: 0, col: 2, format: {align: "center"}},
    ]})).status).toBe("committed");
    const adapter = new RuntimeMsheetFormatAdapter({}), source = runtime.snapshot().document();
    const saved = await adapter.export(source), imported = await adapter.import(saved.bytes);
    expect(saved.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(source);
    expect(imported.document.sheets["sheet-1"].cells.map(cell => cell.data.format?.align))
      .toEqual(["centerAcrossSelection", "centerAcrossSelection", "center"]);
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().format("sheet-1", {row: 0, col: 1}).format?.align).toBe("centerAcrossSelection");}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
