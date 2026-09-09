import {expect, it} from "vitest";
import {SpreadsheetEngine, createPivotRangeSource} from "@msheet/workbook";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
const adapter = new RuntimeMsheetFormatAdapter({});
function fixture() {
  const engine = new SpreadsheetEngine({rows: 60, cols: 16, persistence: null}), sheetId = engine.getState().sheetOrder[0]!;
  engine.setCellInput(sheetId, 0, 0, "Amount"); engine.setCellInput(sheetId, 1, 0, "10");
  expect(engine.addPivotSource(createPivotRangeSource({id: "source", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"]}))).not.toBeNull();
  const pivot = engine.createPivotTable({name: "Report", sourceId: "source", sheetId, anchor: {row: 10, col: 0},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}]}});
  if (!pivot.ok) throw new Error("Expected Pivot");
  const chart = engine.createPivotChartSheetObject(sheetId, {anchor: {cell: {row: 20, col: 4}, width: 420, height: 260}, pivotTableId: pivot.pivotTable.id})!;
  return {document: JSON.parse(JSON.stringify(engine.createWorkbookDocument())), chartId: chart.id};
}
const bytes = (version: number, document: unknown) => new TextEncoder().encode(JSON.stringify({format: "msheet", version,
  [version === 0 ? "workbook" : "document"]: document}));
it.each([0, 1])("retains omitted Pivot refresh and sparse ordinary-chart defaults in native version %s", async version => {
  const {document, chartId} = fixture(); delete document.pivotSources.source.refreshPolicy;
  document.sheetObjects[chartId].chart = {type: "bubble", source: {kind: "pivotTableResult", pivotTableId: "unresolved-ordinary-source", orientation: "columns"}};
  const imported = await adapter.import(bytes(version, document));
  expect(imported.document.pivotSources.source.refreshPolicy).toBe("manual");
  expect(imported.document.sheetObjects[chartId]).toMatchObject({chart: document.sheetObjects[chartId].chart});
  expect((await adapter.import((await adapter.export(imported.document)).bytes)).document).toEqual(imported.document);
});
it.each([0, 1])("discards legacy PivotChart range overrides while preserving presentation in native version %s", async version => {
  const {document, chartId} = fixture(), chart = document.sheetObjects[chartId].chart;
  const range = {sheetId: "discarded-missing-sheet", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}};
  chart.categorySource = range;
  chart.series = [{sourceIndex: 0, name: "Displayed total", valuesSource: range, xValuesSource: range, bubbleSizeSource: range,
    nameSource: {sheetId: "discarded-missing-sheet", cell: {row: 0, col: 0}}}];
  const imported = await adapter.import(bytes(version, document)), object = imported.document.sheetObjects[chartId];
  if (object.kind !== "chart") throw new Error("Expected chart");
  expect(object.chart?.categorySource).toBeUndefined();
  expect(object.chart?.series).toEqual([{sourceIndex: 0, name: "Displayed total"}]);
  expect(object.chart?.source).toEqual(chart.source);
  expect((await adapter.import((await adapter.export(imported.document)).bytes)).document).toEqual(imported.document);
  for (const defect of ["ordinary chart", "presentation", "unknown field"]) {
    const malformed = structuredClone(document), spec = malformed.sheetObjects[chartId].chart;
    if (defect === "ordinary chart") delete spec.pivotChart;
    if (defect === "presentation") spec.series[0].sourceIndex = -1;
    if (defect === "unknown field") spec.series[0].unexpected = true;
    await expect(adapter.import(bytes(version, malformed))).rejects.toMatchObject({code: "invalid-document"});
  }
});
