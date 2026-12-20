import {expect, it} from "vitest";
import {createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {readNativeTestFile} from "./helpers/native-test-file";
import {encodeWorkbookClipboardDocument, decodeWorkbookClipboardDocument} from "../clipboard";

const sheetId = "sheet-1", runs = [{text: "Am", font: {bold: true}}, {text: "ount"}];
async function fixture() {
  const seed = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await seed.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 0, col: 1, input: "Qty"}]});
  await seed.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  const {results, ...authored} = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  authored.sheets[sheetId].cells.find((cell: {row: number; col: number}) => cell.row === 0 && cell.col === 0).data.content.runs = runs;
  const loaded = importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  return loaded.runtime;
}
it("rich table header survives editing another header, native bytes and load", async () => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "Count"}]})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.richText).toEqual(runs);
  const adapter = new RuntimeMsheetFormatAdapter({}), before = runtime.snapshot().document();
  const exported = await adapter.export(before), imported = await adapter.import(exported.bytes);
  expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
  expect(imported.document).toEqual(before);
  const loaded = loadWorkbookRuntime(imported.document, {resultAgreement: "strict"}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.richText).toEqual(runs);
  expect(loaded.runtime.snapshot().document().tables["table-1"].columns.map(column => column.name)).toEqual(["Amount", "Count"]);
  loaded.runtime.dispose(); runtime.dispose();
});
it("clipboard envelope and range document preserve runs when pasted within and across msheet workbooks", async () => {
  const runtime = await fixture(), range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
  const documents = [exportWorkbookRangeDocument(runtime.snapshot().captureRange(sheetId, range))];
  expect(documents).toHaveLength(1); expect(documents[0].sheet.cells).toHaveLength(1);
  const encoded = encodeWorkbookClipboardDocument(documents, "Amount")!;
  const decoded = decodeWorkbookClipboardDocument(encoded, "Amount");
  expect(decoded).toEqual(documents);
  if (!Array.isArray(decoded)) throw Error("Expected envelope array");
  expect(decoded).toHaveLength(1);
  const other = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  for (const target of [runtime, other]) {
    expect((await target.execute({kind: "range.paste", source: importWorkbookRangeDocument(decoded[0]), targetSheetId: sheetId, targetStart: {row: 5, col: 0}})).status).toBe("committed");
    expect(target.snapshot().cell(sheetId, {row: 5, col: 0})).toEqual({input: "Amount", value: "Amount", source: {kind: "text"}, richText: runs});
  }
  other.dispose(); runtime.dispose();
});

it("copying explicit rich text into a header keeps value 1234 through neighbor edit and native reload", async () => {
  const runtime = await fixture();
  const source = exportWorkbookRangeDocument(runtime.snapshot().captureRange(sheetId, {start: {row: 0, col: 0}, end: {row: 0, col: 0}}));
  const clipboard = JSON.parse(JSON.stringify(source));
  clipboard.sheet.cells[0].data.content = {kind: "literal", input: "'1234", value: "1234", source: {kind: "text"},
    runs: [{text: "12", font: {bold: true}}, {text: "34"}]};
  const assertHeader = (view: ReturnType<typeof runtime.snapshot>) => {
    expect(view.cell(sheetId, {row: 0, col: 0})).toEqual({input: "'1234", value: "1234", source: {kind: "text"},
      richText: [{text: "12", font: {bold: true}}, {text: "34"}]});
    expect(view.document().tables["table-1"].columns.map(column => column.name)).toEqual(["1234", "Count"]);
  };
  expect((await runtime.execute({kind: "range.paste", source: importWorkbookRangeDocument(clipboard), targetSheetId: sheetId, targetStart: {row: 0, col: 0}})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "Count"}]})).status).toBe("committed");
  assertHeader(runtime.snapshot());
  const strict = loadWorkbookRuntime(runtime.snapshot().document(), {resultAgreement: "strict"}, () => {});
  expect(strict.status).toBe("loaded"); if (strict.status !== "loaded") throw Error(strict.message);
  assertHeader(strict.runtime.snapshot()); strict.runtime.dispose();
  const adapter = new RuntimeMsheetFormatAdapter({}), saved = await adapter.export(runtime.snapshot().document());
  const imported = await adapter.import(saved.bytes);
  const loaded = loadWorkbookRuntime(imported.document, {resultAgreement: "strict"}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  assertHeader(loaded.runtime.snapshot()); loaded.runtime.dispose(); runtime.dispose();
});
it("prepared native export preserves exact subscript runs in a mixed packed page", async () => {
  const seed = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  expect((await seed.execute({kind: "cells.write", sheetId, writes: Array.from({length: 8}, (_, row) => ({row, col: 0, input: row === 4 ? "H2O" : "plain"}))})).status).toBe("committed");
  const document = JSON.parse(JSON.stringify(seed.snapshot().document())); seed.dispose();
  document.sheets[sheetId].cells[4].data.content.runs = [{text: "H"}, {text: "2", font: {vertAlign: "subscript"}}, {text: "O"}];
  const adapter = new RuntimeMsheetFormatAdapter({}), file = await adapter.export(document);
  const wire = JSON.parse(await readNativeTestFile(file.bytes));
  expect(wire.document.sheets[sheetId].cells.pages).toHaveLength(1);
  expect(wire.document.sheets[sheetId].cells.pages[0]).toHaveLength(8);
  const opened = await adapter.prepareImport(file.bytes);
  const saved = await adapter.exportPrepared(opened.prepared), imported = await adapter.import(saved.bytes);
  expect(imported.document.sheets[sheetId].cells).toHaveLength(8);
  expect(imported.document.sheets[sheetId].cells[4]).toEqual({row: 4, col: 0, data: {content: {kind: "literal", input: "H2O", value: "H2O", source: {kind: "text"},
    runs: [{text: "H"}, {text: "2", font: {vertAlign: "subscript"}}, {text: "O"}]}}});
  const loaded = loadWorkbookRuntime(imported.document, {resultAgreement: "strict"}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().cell(sheetId, {row: 4, col: 0})).toEqual({input: "H2O", value: "H2O", source: {kind: "text"},
    richText: [{text: "H"}, {text: "2", font: {vertAlign: "subscript"}}, {text: "O"}]});
  loaded.runtime.dispose();
});
