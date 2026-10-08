import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 60, cols: 16}, () => {});
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Other"})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "Orders", start: {row: 0, col: 0}, end: {row: 2, col: 1}})).status).toBe("committed");
    expect((await runtime.execute({kind: "name.setRange", name: "LocalSales", sheetId, start: {row: 1, col: 1}, end: {row: 3, col: 1}, scope: {kind: "worksheet", sheetId}})).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Sales", zIndex: 0,
      anchor: {cell: {row: 4, col: 4}, offsetX: 0, offsetY: 0, width: 320, height: 180}, chart: {title: "Sales", type: "column"}}})).status).toBe("committed");
    return JSON.parse(JSON.stringify(runtime.snapshot().document()));
  } finally {runtime.dispose();}
}
function reject(document: Awaited<ReturnType<typeof fixture>>) {
  expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
}
it("rejects invalid chart types and PivotChart claims on ordinary range sources", async () => {
  for (const chart of [{type: "bogus"}, {type: "column", pivotChart: true, source: {kind: "range", sheetId,
    range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, orientation: "columns"}}]) {
    const document = await fixture(); document.sheetObjects["object-1"].chart = chart; reject(document);
  }
});
it("rejects an enum-like false chart option before normalization can omit it", async () => {
  const document = await fixture(); document.sheetObjects["object-1"].chart = {
    type: "column", dataOptions: {blankCellMode: false, includeHiddenRows: true}}; reject(document);
});
it("rejects chart range sources with missing worksheets or out-of-grid bounds", async () => {
  for (const source of [
    {kind: "range", sheetId: "missing-sheet", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, orientation: "columns"},
    {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 60, col: 1}}, orientation: "columns"},
  ]) {
    const document = await fixture(); document.sheetObjects["object-1"].chart = {type: "column", source}; reject(document);
  }
});
it("rejects missing chart tables table columns and named ranges", async () => {
  for (const source of [{kind: "table", tableId: "missing-table", orientation: "columns"},
    {kind: "table", tableId: "table-1", columnIds: ["missing-column"], orientation: "columns"},
    {kind: "namedRange", name: "MissingName", orientation: "columns"}]) {
    const document = await fixture(); document.sheetObjects["object-1"].chart = {source}; reject(document);
  }
});
it("rejects all five original invalid nested chart references", async () => {
  for (const chart of [
    {categorySource: {sheetId: "missing-sheet", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}}},
    {series: [{valuesSource: {sheetId, range: {start: {row: 60, col: 0}, end: {row: 60, col: 0}}}}]},
    {series: [{nameSource: {sheetId: "missing-sheet", cell: {row: 0, col: 0}}, valuesSource: {sheetId, range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}}}]},
    {titleOptions: {source: {sheetId, cell: {row: 60, col: 0}}}},
    {axes: {primaryValue: {title: {source: {sheetId, cell: {row: 0, col: 16}}}}}},
  ]) {
    const document = await fixture(); document.sheetObjects["object-1"].chart = chart; reject(document);
  }
});
it("accepts exact valid table and worksheet-scoped named-range chart references", async () => {
  const base = await fixture(), columns = base.tables["table-1"].columns;
  for (const chart of [
    {pivotChart: false, source: {kind: "table", tableId: "table-1", columnIds: [columns[0].id, columns[1].id], includeTotals: false, orientation: "columns"}},
    {type: "line", source: {kind: "namedRange", name: "LocalSales", orientation: "columns"},
      categorySource: {sheetId, range: {start: {row: 1, col: 0}, end: {row: 3, col: 0}}},
      series: [{nameSource: {sheetId, cell: {row: 0, col: 1}}, valuesSource: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}}}],
      titleOptions: {source: {sheetId, cell: {row: 0, col: 0}}}},
  ]) {
    const document = JSON.parse(JSON.stringify(base)); document.sheetObjects["object-1"].chart = chart;
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
    if (loaded.status === "loaded") {
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      expect(loaded.runtime.snapshot().object("object-1")).toMatchObject({chart});
      loaded.runtime.dispose();
    }
  }
});
it("rejects a worksheet-local name used by a chart on another sheet", async () => {
  const document = await fixture(), object = document.sheetObjects["object-1"];
  object.sheetId = "sheet-2"; object.chart = {source: {kind: "namedRange", name: "LocalSales", orientation: "columns"}};
  reject(document);
});
