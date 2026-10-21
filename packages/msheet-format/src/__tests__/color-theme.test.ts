import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument} from "@msheet/workbook-runtime";
import {OFFICE_COLOR_THEME, resolvedColorHex} from "@msheet/core/colors";
import {RuntimeMsheetFormatAdapter} from "../index";
const id = "sheet-1", coord = {row: 0, col: 0};
it("strict native v5 round-trips raw color specs, complete palette, default text and border ownership", async () => {
  const fresh = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  const palette = {colors: {...OFFICE_COLOR_THEME.colors, lt1: "#112233", dk1: "#404040", lt2: "#c0c0c0", dk2: "#334455"}};
  const loaded = loadWorkbookRuntime({...fresh.snapshot().document(), colorTheme: palette, defaultTextColor: {kind: "theme", slot: "lt2", tint: -0.5}}, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  expect((await runtime.execute({kind: "cells.format", sheetId: id, writes: [{...coord, format: {textColor: {kind: "theme", slot: "dk1", tint: 0.5}, bgColor: {kind: "theme", slot: "lt2", tint: -0.5}}}, {row: 1, col: 0, format: {textColor: "#9f9f9f", bgColor: "#606060"}}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.borders", sheetId: id, writes: [{...coord, side: "bottom", style: {color: {kind: "theme", slot: "lt1"}, width: 2, lineStyle: "dashed"}}, {row: 1, col: 0, side: "top", style: {color: "#112233", width: 3, lineStyle: "double"}}]})).status).toBe("committed");
  const source = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter({});
  const saved = await adapter.export(source), imported = await adapter.import(saved.bytes);
  expect(saved.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
  expect(imported.document).toEqual(source);
  expect(imported.document.sheets[id].cells).toHaveLength(2);
  expect(Object.keys(imported.document.colorTheme!.colors)).toHaveLength(12);
  expect(imported.document.defaultTextColor).toEqual({kind: "theme", slot: "lt2", tint: -0.5});
  expect(imported.document.sheets[id].borderEdges).toEqual({"h:1:0": {start: {style: {color: {kind: "theme", slot: "lt1"}, width: 2, lineStyle: "dashed"}, order: 1}, end: {style: {color: "#112233", width: 3, lineStyle: "double"}, order: 2}}});
  const reloaded = loadWorkbookRuntime(imported.document, {resultAgreement: "strict"}, () => {});
  expect(reloaded.status).toBe("loaded"); if (reloaded.status !== "loaded") throw Error(reloaded.message);
  expect(resolvedColorHex(reloaded.runtime.snapshot().format(id, coord).format!.textColor!)).toBe("#9f9f9f");
  fresh.dispose(); runtime.dispose(); reloaded.runtime.dispose();
});
it("same-version RGB-only native documents retain concrete colors without inferred theme links", async () => {
  const fresh = createWorkbookRuntime({}, () => {}), {defaultTextColor: _default, ...document} = fresh.snapshot().document();
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  await loaded.runtime.execute({kind: "cells.format", sheetId: id, writes: [{...coord, format: {textColor: "#000000", bgColor: "#4472c4"}}]});
  const adapter = new RuntimeMsheetFormatAdapter({}), imported = await adapter.import((await adapter.export(loaded.runtime.snapshot().document())).bytes);
  expect(imported.document.colorTheme).toBeUndefined(); expect(imported.document.defaultTextColor).toBeUndefined();
  expect(imported.document.sheets[id].cells).toHaveLength(1);
  expect(imported.document.sheets[id].cells[0].data.format).toEqual({textColor: "#000000", bgColor: "#4472c4"});
  fresh.dispose(); loaded.runtime.dispose();
});
it("native import and export reject malformed references and incomplete palettes without altering the source", async () => {
  const {encodeNativeDocumentV5} = await import("../native-document-v5");
  const {gzipNativeTestFile} = await import("./helpers/native-test-file");
  const runtime = createWorkbookRuntime({}, () => {}), source = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter({});
  const invalid = [{...source, defaultTextColor: {kind: "theme", slot: "bad"}}, {...source, colorTheme: {colors: {dk1: "#000000"}}}];
  expect(invalid).toHaveLength(2);
  for (const malformed of invalid) {
    await expect(adapter.export(malformed as typeof source)).rejects.toMatchObject({code: "invalid-document"});
    const wire = {format: "msheet", version: 5, document: encodeNativeDocumentV5(malformed as typeof source)};
    await expect(adapter.import(await gzipNativeTestFile(JSON.stringify(wire)))).rejects.toMatchObject({code: "invalid-document"});
    expect(runtime.snapshot().document()).toEqual(source);
  }
  runtime.dispose();
});

it("native saves retain pasted hyperlink font absence and explicit tinted references after undo and redo", async () => {
  const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, source = createWorkbookRuntime(options, () => {});
  const loaded = loadWorkbookRuntime({...source.snapshot().document(), defaultTextColor: "#ff0000", colorTheme: {colors: {...OFFICE_COLOR_THEME.colors, dk1: "#404040"}}}, options, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const target = loaded.runtime;
  expect((await source.execute({kind: "cells.write", sheetId: id, writes: [{...coord, input: '=HYPERLINK("https://example.com","Implicit")'}, {row: 1, col: 0, input: '=HYPERLINK("https://example.com","Explicit")'}, {row: 2, col: 0, input: "Manual"}]})).status).toBe("committed");
  expect((await source.execute({kind: "cells.format", sheetId: id, writes: [{row: 1, col: 0, format: {textColor: {kind: "theme", slot: "dk1", tint: 0.5}}}]})).status).toBe("committed");
  expect((await source.execute({kind: "cells.annotate", sheetId: id, writes: [{row: 2, col: 0, hyperlink: {kind: "external", target: "https://example.com"}}]})).status).toBe("committed");
  const range = {start: coord, end: {row: 2, col: 0}}, wire = exportWorkbookRangeDocument(source.snapshot().captureRange(id, range));
  expect(wire.sheet.cells).toHaveLength(3);
  expect(wire.sheet.cells.map(cell => cell.data.format?.textColor)).toEqual([undefined, {kind: "theme", slot: "dk1", tint: 0.5}, undefined]);
  const result = await target.execute({kind: "range.paste", source: importWorkbookRangeDocument(wire), targetSheetId: id, targetStart: coord});
  expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error("Expected paste");
  const pasted = target.snapshot().document();
  await target.restore(result.commit.history, "undo"); expect(target.snapshot().document().sheets[id].cells).toHaveLength(0);
  await target.restore(result.commit.history, "redo"); expect(target.snapshot().document()).toEqual(pasted);
  const adapter = new RuntimeMsheetFormatAdapter(options), imported = await adapter.import((await adapter.export(pasted)).bytes);
  expect(imported.document).toEqual(pasted);
  expect(imported.document.sheets[id].cells).toHaveLength(3);
  expect(imported.document.sheets[id].cells.map(cell => cell.data.format?.textColor)).toEqual([undefined, {kind: "theme", slot: "dk1", tint: 0.5}, undefined]);
  expect(JSON.stringify(imported.document)).not.toContain("formulaHyperlinkCells");
  const reopened = loadWorkbookRuntime(imported.document, {...options, resultAgreement: "strict"}, () => {});
  expect(reopened.status).toBe("loaded"); if (reopened.status !== "loaded") throw Error(reopened.message);
  expect(reopened.runtime.snapshot().formats(id, range).map(entry => entry.format?.textColor)).toEqual([{hex: "#0563c1"}, {hex: "#9f9f9f"}, {hex: "#0563c1"}]);
  source.dispose(); target.dispose(); reopened.runtime.dispose();
});
