import {expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../index";
vi.mock("@msheet/workbook", () => {throw Error("The public native adapter must not load the old engine.");});
it("losslessly bridges UTF-8 bytes and the current workbook document", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "native adapter"}]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "cells.annotate", sheetId: "sheet-1", writes: [{row: 0, col: 0,
      hyperlink: {kind: "external", target: "https://example.com/docs", display: "Documentation", tooltip: "Open docs"}}]})).toMatchObject({status: "committed"});
    const source = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter({});
    const exported = await adapter.export(source), imported = await adapter.import(exported.bytes);
    expect(imported.document).toEqual(source); expect(imported.diagnostics).toEqual([]);
  } finally {runtime.dispose();}
});
