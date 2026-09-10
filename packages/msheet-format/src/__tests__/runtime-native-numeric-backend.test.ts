import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {SpreadsheetEngine} from "@msheet/workbook";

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
    await expect(new RuntimeMsheetFormatAdapter({}).import(exported.bytes)).rejects.toThrow();
    expect(runtime.snapshot().document()).toEqual(original);
  } finally {runtime.dispose();}
});

it.each([0, 1])("uses the captured numeric backend when migrating native v%s formulas", async version => {
  const numericBackend = {...numberBackend, add: (a: Parameters<typeof numberBackend.add>[0], b: Parameters<typeof numberBackend.add>[1]) => numberBackend.fromNumber(a.value + b.value + 10)};
  const adapter = new RuntimeMsheetFormatAdapter({numericBackend});
  numericBackend.add = numberBackend.add;
  const legacy = new SpreadsheetEngine({persistence: null, rows: 10, cols: 10});
  const id = legacy.getState().sheetOrder[0];
  legacy.setCellInput(id, 0, 0, "=1+2");
  const source = legacy.createWorkbookDocument();
  expect(source.sheets[id].cells["0,0"].value).toEqual({kind: "number", value: 3});
  const bytes = new TextEncoder().encode(JSON.stringify({format: "msheet", version, [version === 0 ? "workbook" : "document"]: source}));
  const imported = await adapter.import(bytes);
  expect(imported.diagnostics).toMatchObject([{code: "legacy-native-migrated"}]);
  expect(imported.document.results.cells[id][0].data.value).toEqual({kind: "number", value: 13});
  expect((await adapter.import((await adapter.export(imported.document)).bytes)).document).toEqual(imported.document);
});
