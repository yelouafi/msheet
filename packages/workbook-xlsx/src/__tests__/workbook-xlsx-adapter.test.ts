import {describe, expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
vi.mock("@msheet/workbook", () => {throw Error("The public runtime adapter must not load the old engine.");});

describe("RuntimeWorkbookXlsxAdapter", () => {
  it("bridges bytes and the canonical workbook document", async () => {
    const runtime = createWorkbookRuntime({}, error => {throw error;});
    const adapter = new RuntimeWorkbookXlsxAdapter();
    try {
      expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "adapter"}]}))
        .toMatchObject({status: "committed"});
      const before = runtime.snapshot(), document = before.document();
      const exported = await adapter.export(document), bytes = exported.bytes.slice();
      const imported = await adapter.import(exported.bytes);
      expect(imported.document.sheets[imported.document.sheetOrder[0]].cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content)
        .toMatchObject({kind: "literal", input: "adapter", value: "adapter"});
      expect(exported.diagnostics).toEqual([]);
      expect(imported.diagnostics).toEqual([]);
      expect(exported.bytes.slice(0, 2)).toEqual(Uint8Array.from([0x50, 0x4b]));
      expect(exported.bytes).toEqual(bytes);
      const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw Error(loaded.message);
      try {expect(loaded.runtime.snapshot().cell(imported.document.sheetOrder[0], {row: 0, col: 0})?.input).toBe("adapter");}
      finally {loaded.runtime.dispose();}
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().document()).toEqual(document);
    } finally {runtime.dispose();}
  });
});
