import {createRichWorkbook} from "./rich-workbook.fixture";
import {expect, it} from "vitest";
import fixture from "../../test-data/golden/everyday-workbook.msheet?raw";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {SpreadsheetEngine} from "@msheet/workbook";
import {writeMsheet} from "../msheet-adapter";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
const adapter = new RuntimeMsheetFormatAdapter({formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
it.each([0, 1])("preserves explicit chart and hyperlink name identities when migrating native version %s", async version => {
  const engine = new SpreadsheetEngine({persistence: null, rows: 10, cols: 10});
  const sheetId = engine.getState().sheetOrder[0];
  engine.setCellInput(sheetId, 1, 0, "4"); engine.setCellInput(sheetId, 1, 2, "9");
  engine.setCellInput(sheetId, 0, 3, "Go");
  engine.defineNamedRange("Data", {sheetId, start: {row: 1, col: 0}});
  engine.defineNamedRange("Data", {sheetId, start: {row: 1, col: 2}, scope: {kind: "worksheet", sheetId}});
  expect(engine.setCellHyperlink(sheetId, 0, 3, {kind: "namedRange", name: "Data", scope: {kind: "workbook"}})).toBe(true);
  const chart = engine.createChartSheetObject(sheetId, {anchor: {cell: {row: 3, col: 3}},
    chart: {source: {kind: "namedRange", name: "Data", scope: {kind: "workbook"}, orientation: "columns"}}})!;
  const legacy = JSON.parse(new TextDecoder().decode(writeMsheet(engine.createWorkbookDocument()))).document;
  const bytes = new TextEncoder().encode(JSON.stringify({format: "msheet", version, [version === 0 ? "workbook" : "document"]: legacy}));
  const imported = await adapter.import(bytes);
  expect(imported.diagnostics).toMatchObject([{code: "legacy-native-migrated"}]);
  const loaded = loadWorkbookRuntime(imported.document, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.status);
  const runtime = loaded.runtime;
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.hyperlink).toMatchObject({name: "Data", scope: {kind: "workbook"}});
  expect(runtime.snapshot().chartData(chart.id)!.series[0].points[0].y.numericValue).toBe(4);
  expect((await runtime.execute({kind: "name.rename", name: "Data", newName: "Results"})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.rename", name: "Data", newName: "Results", scope: {kind: "worksheet", sheetId}})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.hyperlink).toMatchObject({name: "Results", scope: {kind: "workbook"}});
  expect(runtime.snapshot().chartData(chart.id)!.series[0].points[0].y.numericValue).toBe(4);
  const after = runtime.snapshot().document();
  expect((await adapter.import((await adapter.export(after)).bytes)).document).toEqual(after);
  const invalid = structuredClone(legacy);
  invalid.sheets[sheetId].cells["0,3"].hyperlink.scope = {kind: "workbook", sheetId};
  await expect(adapter.import(new TextEncoder().encode(JSON.stringify({format: "msheet", version,
    [version === 0 ? "workbook" : "document"]: invalid})))).rejects.toMatchObject({code: "invalid-document"});
});
it("migrates legacy native versions 0 and 1 and reexports exact native v2 bytes", async () => {
  const engine = new SpreadsheetEngine({persistence: null}); const id = engine.getState().sheetOrder[0];
  engine.setCellInput(id, 0, 0, "42"); engine.setCellInput(id, 1, 0, "=SUM(A1,1)");
  const document = JSON.parse(new TextDecoder().decode(writeMsheet(engine.createWorkbookDocument()))).document;
  for (const version of [0, 1]) {
    const imported = await adapter.import(new TextEncoder().encode(JSON.stringify({format: "msheet", version, [version === 0 ? "workbook" : "document"]: document})));
    expect(imported.diagnostics).toMatchObject([{code: "legacy-native-migrated", severity: "warning"}]);
    expect(imported.document.results.cells[id].find(cell => cell.row === 1)?.data.value).toEqual({kind: "number", value: 43});
    const exported = await adapter.export(imported.document); expect((await adapter.import(exported.bytes)).document).toEqual(imported.document);
  }
});
it("migrates the existing rich native golden workbook without discarding owners", async () => {
  const legacy = JSON.parse(fixture).document, imported = await adapter.import(new TextEncoder().encode(fixture));
  expect(imported.document.sheetOrder).toEqual(legacy.sheetOrder);
  for (const key of ["namedRanges", "tables", "pivotSources", "pivotTables", "sheetObjects"] as const)
    expect(Object.keys(imported.document[key])).toEqual(Object.keys(legacy[key] ?? {}));
});

it("migrates legacy tables, charts, printing, conditional formats and Pivot reports together", async () => {
  const engine = createRichWorkbook();
  const bytes = writeMsheet(engine.createWorkbookDocument());
  const legacy = JSON.parse(new TextDecoder().decode(bytes)).document;
  const imported = await adapter.import(bytes);
  for (const key of ["namedRanges", "tables", "sheetObjects", "customColors"] as const)
    expect(imported.document[key]).toEqual(legacy[key]);
  for (const id of legacy.sheetOrder) {
    for (const key of ["conditionalFormats", "printSettings"] as const)
      expect(imported.document.sheets[id][key]).toEqual(legacy.sheets[id][key]);
  }
  const dataSheetId = legacy.sheetOrder[0];
  expect(imported.document.results.cells[dataSheetId].find(cell => cell.row === 0 && cell.col === 4)?.data.value)
    .toEqual({kind: "number", value: 35});
  expect(imported.document.results.filteredRows[dataSheetId]).toEqual(legacy.sheets[dataSheetId].filteredRows);
  const pivotId = Object.keys(legacy.pivotTables)[0];
  expect(imported.document.results.pivots[pivotId].sourceSnapshot.records).toHaveLength(3);
  expect(imported.document.results.pivots[pivotId].sourceSnapshot.records.map(record => record["native-pivot-source:field:3"]))
    .toEqual([10, 20, 5].map(value => ({kind: "number", value})));
  expect(Object.keys(imported.document.pivotTables)).toEqual(Object.keys(legacy.pivotTables));
  expect(Object.keys(imported.document.pivotSources)).toEqual(Object.keys(legacy.pivotSources));
  expect((await adapter.import((await adapter.export(imported.document)).bytes)).document).toEqual(imported.document);
});
