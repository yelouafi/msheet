import {readAxisFixture, writeAxisFixture, regeneratingAxisFixture} from "./helpers/axis-format-fixture.mjs";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {gzipNativeTestFile, readNativeTestFile} from "./helpers/native-test-file";

it("round-trips native axis metadata losslessly without growing a 26-column grid", async () => {
  const seed = createWorkbookRuntime({rows: 100, cols: 26}, () => {}), document = seed.snapshot().document(); seed.dispose();
  const loaded = loadWorkbookRuntime({...document, sheets: {...document.sheets, "sheet-1": {...document.sheets["sheet-1"],
    columnFormats: [{start: 3, end: 16383, format: {bgColor: "#ffffff"}}],
    rowFormats: [{start: 5, end: 5, format: {bold: true}}],
  }}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const adapter = new RuntimeMsheetFormatAdapter({}), source = loaded.runtime.snapshot().document();
    const saved = await adapter.export(source), imported = await adapter.import(saved.bytes);
    expect(saved.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
    expect(imported.document).toEqual(source);
    expect(imported.document.sheets["sheet-1"].columnFormats).toEqual([{start: 3, end: 16383, format: {bgColor: "#ffffff"}}]);
    expect(imported.document.sheets["sheet-1"].rowFormats).toEqual([{start: 5, end: 5, format: {bold: true}}]);
    expect(imported.document.sheets["sheet-1"].gridCols).toBe(26);
    expect(imported.document.sheets["sheet-1"].cells).toEqual([]);
    if (regeneratingAxisFixture) await writeAxisFixture( JSON.stringify(JSON.parse(await readNativeTestFile(saved.bytes)), null, 2) + "\n");
  } finally {loaded.runtime.dispose();}
});

it("strictly loads the generated axis fixture and exports identical canonical native JSON", async () => {
  const text = await readAxisFixture(), adapter = new RuntimeMsheetFormatAdapter({resultAgreement: "strict"});
  const imported = await adapter.import(await gzipNativeTestFile(text));
  expect(imported.diagnostics).toEqual([]);
  expect(imported.document.sheets["sheet-1"].columnFormats).toEqual([{start: 3, end: 16383, format: {bgColor: "#ffffff"}}]);
  expect(imported.document.sheets["sheet-1"].rowFormats).toEqual([{start: 5, end: 5, format: {bold: true}}]);
  const saved = await adapter.export(imported.document);
  expect(saved.diagnostics).toEqual([]);
  expect(JSON.stringify(JSON.parse(await readNativeTestFile(saved.bytes)), null, 2) + "\n").toBe(text);
});

it.each(["rowFormats", "columnFormats"] as const)("rejects an empty native %s array", async field => {
  const envelope = JSON.parse(await readAxisFixture());
  envelope.document.sheets["sheet-1"][field] = [];
  const adapter = new RuntimeMsheetFormatAdapter({resultAgreement: "strict"});
  await expect(adapter.import(await gzipNativeTestFile(JSON.stringify(envelope)))).rejects.toMatchObject({code: "invalid-document"});
});

it("omits deleted row coverage through native export and strict reload", async () => {
  const adapter = new RuntimeMsheetFormatAdapter({resultAgreement: "strict"});
  const imported = await adapter.import(await gzipNativeTestFile(await readAxisFixture()));
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect((await loaded.runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 5, count: 1})).status).toBe("committed");
    const source = loaded.runtime.snapshot().document();
    expect(Object.hasOwn(source.sheets["sheet-1"], "rowFormats")).toBe(false);
    const saved = await adapter.export(source), envelope = JSON.parse(await readNativeTestFile(saved.bytes));
    expect(saved.diagnostics).toEqual([]);
    expect(Object.hasOwn(envelope.document.sheets["sheet-1"], "rowFormats")).toBe(false);
    const reloaded = await adapter.import(saved.bytes);
    expect(reloaded.diagnostics).toEqual([]);
    expect(reloaded.document).toEqual(source);
    expect(reloaded.document.sheets["sheet-1"].columnFormats).toEqual([{start: 3, end: 16383, format: {bgColor: "#ffffff"}}]);
  } finally {loaded.runtime.dispose();}
});

it("native export and strict load retain explicit-default value and empty cells after clearing axes", async () => {
  const seed = createWorkbookRuntime({rows: 20, cols: 26}, () => {}), document = seed.snapshot().document(); seed.dispose();
  const loaded = loadWorkbookRuntime({...document, sheets: {...document.sheets, "sheet-1": {...document.sheets["sheet-1"],
    columnFormats: [{start: 2, end: 2, format: {bgColor: "#00FF00"}}],
  }}}, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime, coord = {row: 4, col: 2};
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{...coord, input: "7"}]});
    await runtime.execute({kind: "cells.clearFormatting", sheetId: "sheet-1", ranges: [{start: coord, end: {row: 5, col: 2}}]});
    const adapter = new RuntimeMsheetFormatAdapter({resultAgreement: "strict"});
    const saved = await adapter.export(runtime.snapshot().document()), imported = await adapter.import(saved.bytes);
    expect(saved.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
    expect(imported.document.sheets["sheet-1"].cells).toHaveLength(2);
    const reloaded = loadWorkbookRuntime(imported.document, {}, () => {});
    if (reloaded.status !== "loaded") throw Error(reloaded.message);
    try {
      expect(reloaded.runtime.snapshot().cell("sheet-1", coord)?.format).toEqual({});
      expect(reloaded.runtime.snapshot().cell("sheet-1", {row: 5, col: 2})).toMatchObject({input: "", format: {}});
      expect(reloaded.runtime.snapshot().format("sheet-1", coord).format?.bgColor).toBeUndefined();
    } finally {reloaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
