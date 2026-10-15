import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";

it("captures numeric semantics for exact native export validation and reload", async () => {
  const numericBackend = {...numberBackend, add: (a: Parameters<typeof numberBackend.add>[0], b: Parameters<typeof numberBackend.add>[1]) => numberBackend.fromNumber(a.value + b.value + 10)};
  const runtime = createWorkbookRuntime({numericBackend}, () => {});
  const adapter = new RuntimeMsheetFormatAdapter({numericBackend});
  numericBackend.add = numberBackend.add;
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+2"}]})).status).toBe("committed");
    const original = runtime.snapshot().document(), exported = await adapter.export(original);
    expect((await adapter.import(exported.bytes)).document).toEqual(original);
    expect(original.results.cells["sheet-1"][0].data.value).toEqual({kind: "number", value: 13});
    expect((await new RuntimeMsheetFormatAdapter({}).import(exported.bytes)).document.results.cells["sheet-1"][0].data.value).toEqual({kind: "number", value: 3});
    expect(runtime.snapshot().document()).toEqual(original);
  } finally {runtime.dispose();}
});
