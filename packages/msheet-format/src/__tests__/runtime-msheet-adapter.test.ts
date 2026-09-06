import { expect, it, vi } from "vitest";
import { RuntimeMsheetFormatAdapter } from "@msheet/msheet-format/runtime";
import { createWorkbookRuntime, loadWorkbookRuntime } from "@msheet/workbook-runtime";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 15, ...options}, () => {});
  await runtime.execute({kind: "table.create", name: "Sales", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 3, col: 0}});
  await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
    {row: 4, col: 0, input: "Résumé ✓"}, {row: 10, col: 0, input: "=RAND()"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Summary", sheetId: "sheet-1", anchor: {row: 0, col: 5},
    source: {kind: "table", tableId: "table-1", refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: []}})).status).toBe("committed");
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "19"}]});
  return runtime;
}

it("round-trips native v2 retained results, authored overrides and Unicode through the public runtime", async () => {
  const runtime = await fixture(), before = runtime.snapshot(), adapter = new RuntimeMsheetFormatAdapter(options);
  const exported = await adapter.export(before.document());
  expect(exported.diagnostics).toEqual([]);
  expect(JSON.parse(new TextDecoder().decode(exported.bytes)).version).toBe(2);
  const imported = await adapter.import(exported.bytes);
  expect(imported.document).toEqual(before.document()); expect(imported.diagnostics).toEqual([]);
  // This suite installs global legacy formula defaults. The replacement must
  // still require its own host packs rather than borrowing that ambient state.
  await expect(new RuntimeMsheetFormatAdapter({}).import(exported.bytes)).rejects.toMatchObject({code: "invalid-document"});
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect((await loaded.runtime.execute({kind: "sheet.create", name: "After reload"})).status).toBe("committed");
  expect(runtime.snapshot()).toBe(before);
});

it("rejects malformed encoding/envelopes and requires explicit legacy-version migration", async () => {
  const adapter = new RuntimeMsheetFormatAdapter({});
  await expect(adapter.import(new Uint8Array([255]))).rejects.toMatchObject({code: "invalid-json"});
  for (const [value, code] of [[null, "invalid-envelope"], [{format: "other", version: 2}, "invalid-envelope"],
    [{format: "msheet", version: 1, document: {}}, "unsupported-version"], [{format: "msheet", version: 3, document: {}}, "unsupported-version"],
    [{format: "msheet", version: 2}, "invalid-envelope"], [{format: "msheet", version: 2, document: {}, extra: true}, "invalid-envelope"],
    [{format: "msheet", version: 2, document: {}}, "invalid-document"]]) {
    await expect(adapter.import(new TextEncoder().encode(JSON.stringify(value)))).rejects.toMatchObject({code});
  }
});

it("bounds bytes and semantic work and validates exports before invoking serialization hooks", async () => {
  const runtime = await fixture(), document = runtime.snapshot().document();
  const small = new RuntimeMsheetFormatAdapter({...options, maxFileBytes: 10});
  await expect(small.import(new Uint8Array(11))).rejects.toMatchObject({code: "invalid-envelope"});
  await expect(small.export(document)).rejects.toMatchObject({code: "invalid-envelope"});
  const limited = new RuntimeMsheetFormatAdapter({...options, calculationLimits: {maxCellReads: 1}});
  await expect(limited.export(document)).rejects.toMatchObject({code: "invalid-document"});
  const getter = vi.fn(), input = {...document}; Object.defineProperty(input, "sheets", {get: getter});
  const adapter = new RuntimeMsheetFormatAdapter(options);
  await expect(adapter.export(input)).rejects.toMatchObject({code: "invalid-document"});
  const toJSON = vi.fn(() => document);
  const hooked = {...document, toJSON};
  await expect(adapter.export(hooked)).rejects.toMatchObject({code: "invalid-document"});
  expect(getter).not.toHaveBeenCalled(); expect(toJSON).not.toHaveBeenCalled();
});

it("round-trips exact chart areas through native bytes and later structural edits", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  const reference = {sheetId: "sheet-1", areas: [
    {start: {row: 1, col: 1}, end: {row: 2, col: 1}},
    {start: {row: 5, col: 1}, end: {row: 6, col: 1}},
  ]};
  expect((await runtime.execute({kind: "chart.create", definition: {name: "Areas", sheetId: "sheet-1", zIndex: 0,
    anchor: {cell: {row: 10, col: 3}, offsetX: 0, offsetY: 0, width: 100, height: 100},
    chart: {source: {...reference, kind: "range", orientation: "columns"}, categorySource: reference,
      series: [{valuesSource: reference, xValuesSource: reference, bubbleSizeSource: reference}]},
  }})).status).toBe("committed");
  const adapter = new RuntimeMsheetFormatAdapter({}), document = runtime.snapshot().document();
  const exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
  expect(imported.document).toEqual(document); expect(imported.diagnostics).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  expect((await loaded.runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 3, count: 2})).status).toBe("committed");
  const chart = Object.values(loaded.runtime.snapshot().document().sheetObjects).find(object => object.kind === "chart");
  expect(chart?.chart?.categorySource).toEqual({sheetId: "sheet-1", range: {start: {row: 1, col: 1}, end: {row: 4, col: 1}}});
});

it("round-trips multi-area hyperlink metadata through native bytes", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  const hyperlink = {kind: "range" as const, sheetId: "unresolved", tooltip: "Tip", display: "Jump", areas: [
    {start: {row: 1, col: 0}, end: {row: 2, col: 0}}, {start: {row: 5, col: 0}, end: {row: 6, col: 0}},
  ]};
  expect((await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, hyperlink}]})).status).toBe("committed");
  const adapter = new RuntimeMsheetFormatAdapter({}), exported = await adapter.export(runtime.snapshot().document());
  const imported = await adapter.import(exported.bytes), loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.hyperlink).toEqual(hyperlink);
  expect(imported.diagnostics).toEqual([]);
});

it("round-trips static union names and charts retaining their name identity", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  const sheetName = runtime.snapshot().sheets[0].name;
  expect((await runtime.execute({kind: "name.setFormula", name: "StaticAreas", sheetId, baseCell: {row: 0, col: 0},
    refersTo: `=(${sheetName}!$B$1:$B$2,${sheetName}!$B$5:$B$6)`})).status).toBe("committed");
  expect((await runtime.execute({kind: "chart.create", definition: {name: "Named areas", sheetId, zIndex: 0,
    anchor: {cell: {row: 10, col: 3}, offsetX: 0, offsetY: 0, width: 100, height: 100},
    chart: {source: {kind: "namedRange", name: "StaticAreas", orientation: "columns"}},
  }})).status).toBe("committed");
  const adapter = new RuntimeMsheetFormatAdapter({}), document = runtime.snapshot().document();
  const exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
  expect(imported.document).toEqual(document); expect(imported.diagnostics).toEqual([]);
});
