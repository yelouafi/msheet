import {readSheetFilteredRows} from "@msheet/workbook-runtime";
import {gzipNativeTestFile, readNativeTestFile} from "./helpers/native-test-file";
import {encodeNativeDocumentV5, decodeNativeDocumentV5} from "../native-document-v5";
import { expect, it, vi } from "vitest";
import { RuntimeMsheetFormatAdapter } from "@msheet/msheet-format/runtime";
import { exportRuntimeMsheet } from "../export-runtime-msheet";
import { createWorkbookRuntime, loadWorkbookRuntime, loadPreparedWorkbookRuntime } from "@msheet/workbook-runtime";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import {setDefaultFormulaFunctionPacks} from "@msheet/formula-language";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
it("round-trips explicit chart and hyperlink name scopes without losing broken identities", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "5"}, {row: 1, col: 2, input: "9"}]});
  await runtime.execute({kind: "name.setRange", name: "Data", sheetId, start: {row: 1, col: 0}});
  await runtime.execute({kind: "name.setRange", name: "Data", sheetId, start: {row: 1, col: 2}, scope: {kind: "worksheet", sheetId}});
  await runtime.execute({kind: "cells.annotate", sheetId, writes: [
    {row: 0, col: 0, hyperlink: {kind: "namedRange", name: "Data", scope: {kind: "workbook"}}},
    {row: 2, col: 0, hyperlink: {kind: "namedRange", name: "Missing", scope: {kind: "worksheet", sheetId: "deleted"}}}]});
  expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Scoped", zIndex: 0,
    anchor: {cell: {row: 3, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    chart: {source: {kind: "namedRange", name: "Data", scope: {kind: "workbook"}, orientation: "columns"}}}})).status).toBe("committed");
  const before = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter({});
  const exported = await adapter.export(before), imported = await adapter.import(exported.bytes);
  expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
  expect(imported.document).toEqual(before);
  const loaded = loadWorkbookRuntime(imported.document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  expect(loaded.runtime.snapshot().chartData("object-1")!.series[0].points[0].y.numericValue).toBe(5);
});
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

it("round-trips native v5 retained captures, authored overrides and Unicode through the public runtime", async () => {
  const runtime = await fixture(), before = runtime.snapshot(), adapter = new RuntimeMsheetFormatAdapter(options);
  const exported = await adapter.export(before.document());
  expect(exported.diagnostics).toEqual([]);
  expect(JSON.parse(await readNativeTestFile(exported.bytes)).version).toBe(5);
  const imported = await adapter.import(exported.bytes);
  expect(imported.document).toEqual(before.document()); expect(imported.diagnostics).toEqual([]);
  // Only this assertion installs ambient defaults: native loading must still
  // require its own host packs rather than borrowing that global registry.
  setDefaultFormulaFunctionPacks(FORMULA_FUNCTION_PACKS);
  try {
    expect((await new RuntimeMsheetFormatAdapter({}).import(exported.bytes)).document.results.cells["sheet-1"].find(cell => cell.row === 10 && cell.col === 0)?.data.value).toMatchObject({kind: "error", type: "#NAME?"});
  } finally {setDefaultFormulaFunctionPacks([]);}
  const loaded = loadWorkbookRuntime(imported.document, options, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect((await loaded.runtime.execute({kind: "sheet.create", name: "After reload"})).status).toBe("committed");
  expect(runtime.snapshot()).toBe(before);
});

it("adopts prepared native loads with exact volatile, manual Pivot and authored state", async () => {
  const runtime = await fixture(), document = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter(options);
  const exported = await adapter.export(document), prepared = await adapter.prepareImport(exported.bytes);
  const canonical = await adapter.exportPrepared(prepared.prepared);
  const loaded = loadPreparedWorkbookRuntime(prepared.prepared, {}, error => {throw error;});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    expect(prepared.report.changedPivots).toBe(0);
    expect(loaded.runtime.snapshot().document()).toEqual(document);
    expect((await adapter.import(canonical.bytes)).document).toEqual(document);
    expect((await loaded.runtime.execute({kind: "sheet.create", name: "After prepared open"})).status).toBe("committed");
  } finally {loaded.runtime.dispose(); runtime.dispose();}
});

it("rejects malformed encoding/envelopes and unsupported native versions", async () => {
  const adapter = new RuntimeMsheetFormatAdapter({});
  await expect(adapter.import(new Uint8Array([255]))).rejects.toMatchObject({code: "invalid-compression"});
  for (const [value, code] of [[null, "invalid-envelope"], [{format: "other", version: 5}, "invalid-envelope"],
    [{format: "msheet", version: 1, document: {}}, "unsupported-version"], [{format: "msheet", version: 2, document: {}}, "unsupported-version"],
    [{format: "msheet", version: 5}, "invalid-envelope"], [{format: "msheet", version: 5, document: {}, extra: true}, "invalid-envelope"],
    [{format: "msheet", version: 5, document: {}}, "invalid-document"]]) {
    await expect(adapter.import(await gzipNativeTestFile(JSON.stringify(value)))).rejects.toMatchObject({code});
  }
});

it("bounds bytes and semantic work and validates exports before invoking serialization hooks", async () => {
  const runtime = await fixture(), document = runtime.snapshot().document();
  const small = new RuntimeMsheetFormatAdapter({...options, maxFileBytes: 10});
  await expect(small.import(new Uint8Array(11))).rejects.toMatchObject({code: "too-large"});
  await expect(small.export(document)).rejects.toMatchObject({code: "too-large"});
  // Calculation limits bound each computation, not the document: a document of
  // cheap formulas exports under tiny limits, a formula over the limit does not.
  const limited = new RuntimeMsheetFormatAdapter({...options, calculationLimits: {maxCellReads: 1}});
  expect((await limited.export(document)).bytes.length).toBeGreaterThan(0);
  const summing = createWorkbookRuntime({rows: 20, cols: 5, ...options}, () => {});
  await summing.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "2"}, {row: 0, col: 1, input: "=SUM(A1:A2)"}]});
  await expect(limited.export(JSON.parse(JSON.stringify(summing.snapshot().document())))).rejects.toMatchObject({code: "invalid-document"});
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

it("exposes the shared native error identity without requiring legacy document validation", async () => {
  const runtimeEntry = await import("@msheet/msheet-format/runtime");
  const legacyEntry = await import("@msheet/msheet-format");
  expect(runtimeEntry.NativeWorkbookFormatError).toBe(legacyEntry.NativeWorkbookFormatError);
  try {
    await new runtimeEntry.RuntimeMsheetFormatAdapter({}).import(new Uint8Array([255]));
    throw new Error("Malformed compression was accepted");
  } catch (error) {
    expect(error).toBeInstanceOf(runtimeEntry.NativeWorkbookFormatError);
    expect(error).toMatchObject({code: "invalid-compression"});
  }
});
it("round-trips retained Bubble source layout while the chart is displayed as Pie", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  await runtime.execute({kind: "cells.write", sheetId, writes: [["1", "10", "100"], ["2", "20", "200"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {type: "pie", source: {kind: "range", sheetId, orientation: "columns", layout: "bubble", range: {start: {row: 0, col: 0}, end: {row: 1, col: 2}}},
      series: [{sourceIndex: 1}, {sourceIndex: 0}, {sourceIndex: 2}]}}});
  const before = runtime.snapshot().document(), adapter = new RuntimeMsheetFormatAdapter({});
  const encoded = await adapter.export(before), decoded = await adapter.import(encoded.bytes);
  expect(decoded.document).toEqual(before);
  const loaded = loadWorkbookRuntime(decoded.document, {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.runtime.snapshot().chartData("object-1")!.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20]);
});

it.each([null, 40])("round-trips automatic row minimum %j through native bytes", async baseSize => {
  const runtime = createWorkbookRuntime({}, () => {}), adapter = new RuntimeMsheetFormatAdapter({});
  const row = {sheetId: "sheet-1", row: 0, baseSize, size: 72};
  runtime.attachRowHeightResolver(() => ({updates: [{sheetId: "sheet-1", writes: [{index: 0, size: 72}]}], automaticRows: [row]}));
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "wrapped"}]});
  const document = runtime.snapshot().document();
  const encoded = await adapter.export(document), decoded = await adapter.import(encoded.bytes);
  expect(decoded.document).toEqual(document); expect(decoded.diagnostics).toEqual([]);
  runtime.dispose();
  const loaded = loadWorkbookRuntime(decoded.document, {}, () => {});
  if (loaded.status !== "loaded") throw Error(loaded.message);
  loaded.runtime.attachRowHeightResolver(input => {
    expect(input.automaticRows).toEqual([row]);
    return {updates: [{sheetId: "sheet-1", writes: [{index: 0, size: baseSize}]}], automaticRows: []};
  });
  expect((await loaded.runtime.refreshRowHeights().result).status).toBe("committed");
  expect(loaded.runtime.snapshot().sheet("sheet-1").rowHeights[0]).toBe(baseSize ?? undefined);
  const shrunk = await adapter.import((await adapter.export(loaded.runtime.snapshot().document())).bytes);
  expect(shrunk.document.results.automaticRows).toBeUndefined(); loaded.runtime.dispose();
});

it("rejects removed native saved results in both host agreement modes and keeps full-document export strict", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+1"}]});
  try {
    const adapter = new RuntimeMsheetFormatAdapter({}), source = runtime.snapshot().document();
    const envelope = JSON.parse(await readNativeTestFile((await adapter.export(source)).bytes));
    expect(envelope.document.results).not.toHaveProperty("cells");
    envelope.document.results.cells = {"sheet-1": {values: [99]}};
    const stale = await gzipNativeTestFile(JSON.stringify(envelope));
    for (const resultAgreement of ["strict", "recompute"] as const) {
      const selected = new RuntimeMsheetFormatAdapter({resultAgreement});
      await expect(selected.import(stale)).rejects.toMatchObject({code: "invalid-document"});
      const staleDocument = JSON.parse(JSON.stringify(source));
      staleDocument.results.cells["sheet-1"][0].data.value.value = 99;
      await expect(selected.export(staleDocument)).rejects.toMatchObject({code: "invalid-document"});
    }
  } finally {runtime.dispose();}
});

it("exports a document whose over-limit formula is already recorded as #CALC!, and rejects any other disagreement", async () => {
  const live = createWorkbookRuntime({rows: 60, cols: 5, ...options}, () => {});
  await live.execute({kind: "cells.write", sheetId: "sheet-1", writes: [...Array.from({length: 50}, (_, row) => ({row, col: 2, input: "1"})),
    {row: 0, col: 0, input: "=SUM(C1:C50)"}, {row: 0, col: 1, input: "=7"}]});
  const limits = {...options, calculationLimits: {maxCellReads: 10}};
  const opened = loadWorkbookRuntime(live.snapshot().document(), {...limits, resultAgreement: "recompute"}, () => {});
  if (opened.status !== "loaded") throw Error(opened.message);
  const published = opened.runtime.snapshot().document();
  const adapter = new RuntimeMsheetFormatAdapter(limits);
  const exported = await adapter.export(published);
  // Load the exported document itself (no repairing import) so the saved bytes must already agree.
  const savedDocument = decodeNativeDocumentV5(JSON.parse(await readNativeTestFile(exported.bytes)).document);
  const reloaded = loadWorkbookRuntime(savedDocument, {...limits, resultAgreement: "strict"}, () => {});
  if (reloaded.status !== "loaded") throw Error(reloaded.message);
  expect(reloaded.report).toMatchObject({resourceErrors: 1, changedCells: 0, changedPivots: 0, droppedClaimCells: 0});
  expect(reloaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "error", type: "#CALC!"});
  expect(reloaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 7});
  // A different disagreement in the same document is still refused.
  const tampered = JSON.parse(JSON.stringify(published));
  tampered.results.cells["sheet-1"].find((cell: {row: number; col: number}) => cell.row === 0 && cell.col === 1).data.value = {kind: "number", value: 8};
  await expect(adapter.export(tampered)).rejects.toMatchObject({code: "invalid-document"});
});

it("refuses to export an out-of-body filter snapshot even when resource errors are accepted", async () => {
  const live = createWorkbookRuntime({rows: 60, cols: 5, ...options}, () => {}), sheetId = "sheet-1";
  const commit = async (command: Parameters<typeof live.execute>[0]) => expect(await live.execute(command)).toMatchObject({status: "committed"});
  await commit({kind: "cells.write", sheetId, writes: [...Array.from({length: 50}, (_, row) => ({row, col: 2, input: "1"})),
    {row: 0, col: 3, input: "=SUM(C1:C50)"}, {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "7"}, {row: 2, col: 0, input: "3"}]});
  await commit({kind: "table.create", sheetId, name: "Amounts", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  await commit({kind: "filter.set", target: {kind: "table", sheetId, tableId: "table-1"}, criteria: {0: {type: "greaterThan", value: 5}}});
  const limits = {...options, calculationLimits: {maxCellReads: 10}};
  const opened = loadWorkbookRuntime(live.snapshot().document(), {...limits, resultAgreement: "recompute"}, () => {});
  if (opened.status !== "loaded") throw Error(opened.message);
  const published = opened.runtime.snapshot().document();
  expect(readSheetFilteredRows(published, sheetId)).toEqual({2: true});
  const adapter = new RuntimeMsheetFormatAdapter(limits);
  expect((await adapter.export(published)).bytes.length).toBeGreaterThan(0);
  const tampered = JSON.parse(JSON.stringify(published));
  tampered.tables["table-1"].filter.hiddenRows = {0: true};
  await expect(adapter.export(tampered)).rejects.toMatchObject({code: "invalid-document"});
});

it("exportRuntimeMsheet validates strictly even when the caller asks for recompute", async () => {
  const live = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  await live.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+1"}]});
  const stale = JSON.parse(JSON.stringify(live.snapshot().document()));
  const cell = stale.results.cells["sheet-1"].find((c: {row: number; col: number}) => c.row === 0 && c.col === 0);
  cell.data.value = {kind: "number", value: 99};
  await expect(exportRuntimeMsheet(stale, {resultAgreement: "recompute"} as never)).rejects.toMatchObject({code: "invalid-document"});
});

it.each(["strict", "recompute"] as const)("preserves load-refusal codes across native import in %s mode", async resultAgreement => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, ...options}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "=10"}, {row: 1, col: 1, input: "x"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, hasHeaders: true,
      range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, criteria: {0: {type: "greaterThan", value: 5}}})).status).toBe("committed");
    const filter: any = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(filter.sheets["sheet-1"].cells).toHaveLength(3);
    filter.sheets["sheet-1"].cells[1].data.content.formula = "=IF(SUBTOTAL(103,B2:B2)=1,0,10)";
    const native = async (document: typeof filter) => gzipNativeTestFile(JSON.stringify({format: "msheet", version: 5, document: encodeNativeDocumentV5(document)}));
    const adapter = new RuntimeMsheetFormatAdapter({...options, resultAgreement});
    const openedFilter = await adapter.import(await native(filter));
    expect(readSheetFilteredRows(openedFilter.document, "sheet-1")).toEqual({});

    expect((await runtime.execute({kind: "filter.remove", target: {kind: "range", sheetId: "sheet-1"}})).status).toBe("committed");
    expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-1", anchor: {row: 0, col: 4},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    const pivot: any = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(pivot.sheets["sheet-1"].cells).toHaveLength(3);
    pivot.sheets["sheet-1"].cells[1].data.content.formula = "=F2";
    await expect(adapter.import(await native(pivot))).rejects.toMatchObject({code: "pivotDependencyCycle",
      message: "Pivot calculation contains a dependency cycle."});

    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 0, input: "=1"}, {row: 4, col: 0, input: "=A2+A6"}]})).status).toBe("committed");
    const bytes = (await new RuntimeMsheetFormatAdapter(options).export(runtime.snapshot().document())).bytes;
    await expect(new RuntimeMsheetFormatAdapter({...options, resultAgreement, calculationLimits: {maxDependencyEdges: 1}}).import(bytes))
      .rejects.toMatchObject({code: "calculationLimit", message: "Calculation limit exceeded: maxDependencyEdges"});
  } finally {runtime.dispose();}
});

it.each([17, 24])("round-trips explicit worksheet default row height %j through native bytes", async defaultRowHeight => {
  const seed = createWorkbookRuntime({}, () => {}), document = seed.snapshot().document(); seed.dispose();
  const authored = {...document, sheets: {...document.sheets, "sheet-1": {...document.sheets["sheet-1"], defaultRowHeight}}};
  const loaded = loadWorkbookRuntime(authored, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const adapter = new RuntimeMsheetFormatAdapter({});
    const saved = await adapter.export(loaded.runtime.snapshot().document());
    const restored = await adapter.import(saved.bytes);
    expect(restored.diagnostics).toEqual([]);
    expect(restored.document).toEqual(authored);
    expect(restored.document.sheets["sheet-1"].defaultRowHeight).toBe(defaultRowHeight);
  } finally {loaded.runtime.dispose();}
});
