import {prepareCellShiftChartReferences} from "../features/cell-shift-chart-references";
import {moveChartReferences} from "../features/move-chart-references";
import {CellShift} from "../internal/cell-shift";
import {createUnmeteredBudget} from "../model/calculation-limits";
import {chartSourceLineIdentity} from "../chart-series-source";
import {resolveChartMatrixSeries} from "../features/resolve-chart-matrix-series";
import {detachData} from "../internal/detach-data";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, resolveChartSeriesSource, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
const range = (r: number, c: number, er = r, ec = c) => ({start: {row: r, col: c}, end: {row: er, col: ec}});
const line = (c: number, rows = false, r = 1, end = 3) => ({sheetId, range: rows ? range(c, r, c, end) : range(r, c, end, c)});
const values = (runtime: ReturnType<typeof createWorkbookRuntime>, id = objectId) => runtime.snapshot().chartData(id)?.series.map(s => s.points.map(p => p.y.numericValue)) ?? [];
async function fixture(rows = false) {
  const runtime = createWorkbookRuntime({rows: 30, cols: 30}, () => {});
  const matrix = [["Month", "Sales", "Costs", "Profit"], ["Jan", "10", "4", "6"], ["Feb", "20", "6", "14"], ["Mar", "30", "8", "22"]];
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, c) => ({row: rows ? c : r, col: rows ? r : c, input})))})).status).toBe("committed");
  const definition = {sheetId, name: "Lines", zIndex: 1, anchor: {cell: {row: 10, col: 10}, offsetX: 0, offsetY: 0, width: 360, height: 240},
    chart: {type: "column" as const, source: {kind: "range" as const, sheetId, orientation: rows ? "rows" as const : "columns" as const, range: range(0, 0, 3, 3)},
      series: [{sourceLine: line(1, rows), name: "Revenue"}, {sourceLine: line(3, rows), name: "Profit"}, {sourceLine: line(2, rows), name: "Costs", style: {line: {width: 3}}}]}};
  expect((await runtime.execute({kind: "chart.create", definition})).status).toBe("committed");
  expect((await runtime.execute({kind: "chart.create", definition: {...definition, name: "Implicit", chart: {...definition.chart, series: undefined}}})).status).toBe("committed");
  expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
  return runtime;
}
function chartState(snapshot: ReturnType<ReturnType<typeof createWorkbookRuntime>["snapshot"]>) {
  return Object.values(snapshot.document().sheetObjects).filter(object => object.kind === "chart").map(object => ({
    id: object.id, data: snapshot.chartData(object.id), definitions: snapshot.chartSeriesDefinitions(object.id),
  }));
}
async function edit(runtime: ReturnType<typeof createWorkbookRuntime>, command: WorkbookCommand, expectedChart?: ChartDefinition["chart"]) {
  const before = runtime.snapshot(), beforeCharts = chartState(before), result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot(), afterCharts = chartState(after);
  if (expectedChart) expect(after.object(objectId)?.chart).toEqual(expectedChart);
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect(chartState(runtime.snapshot())).toEqual(beforeCharts);
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  expect(chartState(runtime.snapshot())).toEqual(afterCharts);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  expect(loaded.runtime.snapshot().document()).toEqual(after.document());
  expect(chartState(loaded.runtime.snapshot())).toEqual(afterCharts);
  loaded.runtime.dispose();
}
const splice = (axis: "row" | "column", operation: "insert" | "delete", index: number, count = 1): WorkbookCommand => ({kind: "sheet.spliceAxis", sheetId, axis, operation, index, count});
const tableId = "table-1";
async function tableFixture(explicit = false, rows = false, includeTotals = false) {
  const runtime = createWorkbookRuntime({rows: 30, cols: 30}, () => {});
  const matrix = [["Month", "Sales", "Costs", "Profit"], ["Jan", "10", "4", "6"], ["Feb", "20", "6", "14"], ["Mar", "30", "8", "22"]];
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, c) => ({row: rows ? c : r, col: rows ? r : c, input})))})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.create", sheetId, name: "Data", start: {row: 0, col: 0}, end: {row: 3, col: 3}})).status).toBe("committed");
  expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Table lines", zIndex: 1,
    anchor: {cell: {row: 15, col: 10}, offsetX: 0, offsetY: 0, width: 360, height: 240},
    chart: {type: "column", source: {kind: "table", tableId, orientation: rows ? "rows" : "columns", includeTotals,
      ...(explicit ? {columnIds: ["column_1", "column_2", "column_3", "column_4"]} : {})},
    series: [{sourceLine: line(1, rows), name: "Revenue"}, {sourceLine: line(3, rows), name: "Profit"}, {sourceLine: line(2, rows), name: "Costs", style: {line: {width: 3}}}]}}})).status).toBe("committed");
  expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
  return runtime;
}
for (const explicit of [false, true]) {
  const mode = explicit ? "explicit columnIds" : "omitted columnIds";
  it(`table insert and series deletion preserve selected data (${mode})`, async () => {
    const runtime = await tableFixture(explicit);
    try {
      await edit(runtime, splice("column", "insert", 2));
      expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
      expect(runtime.snapshot().object(objectId)?.chart?.series).toEqual([
        {sourceLine: line(1), name: "Revenue"}, {sourceLine: line(4), name: "Profit"}, {sourceLine: line(3), name: "Costs", style: {line: {width: 3}}},
      ]);
      expect(runtime.snapshot().object(objectId)?.chart?.source).toEqual({kind: "table", tableId, orientation: "columns", includeTotals: false,
        ...(explicit ? {columnIds: ["column_1", "column_2", "column_3", "column_4"]} : {})});
      expect(runtime.snapshot().tables[tableId].columns).toHaveLength(5);
      expect(runtime.snapshot().chartData(objectId)?.series.map(s => s.name)).toEqual(["Revenue", "Profit", "Costs"]);
      await edit(runtime, splice("column", "delete", 3));
      expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22]]);
      expect(runtime.snapshot().object(objectId)?.chart?.series).toEqual([{sourceLine: line(1), name: "Revenue"}, {sourceLine: line(3), name: "Profit"}]);
      expect(runtime.snapshot().object(objectId)?.chart?.source).toEqual({kind: "table", tableId, orientation: "columns", includeTotals: false,
        ...(explicit ? {columnIds: ["column_1", "column_2", "column_4"]} : {})});
      expect(runtime.snapshot().tables[tableId].columns).toHaveLength(4);
    } finally {runtime.dispose();}
  });
  it(`table category deletion leaves the new category line unresolved (${mode})`, async () => {
    const runtime = await tableFixture(explicit);
    try {
      await edit(runtime, splice("column", "delete", 0));
      expect(runtime.snapshot().object(objectId)?.chart?.series).toEqual([
        {sourceLine: line(0), name: "Revenue"}, {sourceLine: line(2), name: "Profit"}, {sourceLine: line(1), name: "Costs", style: {line: {width: 3}}},
      ]);
      expect(values(runtime)).toEqual([[6, 14, 22], [4, 6, 8]]);
      expect(runtime.snapshot().chartData(objectId)?.series.map(s => s.name)).toEqual(["Profit", "Costs"]);
      expect(runtime.snapshot().chartData(objectId)?.categories.map(c => c.text)).toEqual(["10", "20", "30"]);
      expect(runtime.snapshot().object(objectId)?.chart?.source).toEqual({kind: "table", tableId, orientation: "columns", includeTotals: false,
        ...(explicit ? {columnIds: ["column_2", "column_3", "column_4"]} : {})});
    } finally {runtime.dispose();}
  });
  it(`table row line resolves again after source re-expansion (${mode})`, async () => {
    // Shrinking rows retains the explicit column selection as well as the cells.
    const runtime = await tableFixture(explicit, true);
    try {
      await edit(runtime, {kind: "table.resizeRows", tableId, bodyRows: 1, newRowsPolicy: "preserve", totalsContentPolicy: "reject"});
      expect(values(runtime)).toEqual([[10, 20, 30]]);
      expect(runtime.snapshot().object(objectId)?.chart?.series).toHaveLength(3);
      expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(1, true), line(3, true), line(2, true)]);
      await edit(runtime, splice("row", "insert", 2));
      expect(values(runtime)).toEqual([[10, 20, 30]]);
      expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(1, true), line(4, true), line(3, true)]);
      await edit(runtime, {kind: "table.resizeRows", tableId, bodyRows: 4, newRowsPolicy: "preserve", totalsContentPolicy: "reject"});
      expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
      expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(1, true), line(4, true), line(3, true)]);
      expect(runtime.snapshot().chartData(objectId)?.series.map(s => s.name)).toEqual(["Revenue", "Profit", "Costs"]);
    } finally {runtime.dispose();}
  });
  it(`table conversion materializes sourceLine entries on their original cells (${mode})`, async () => {
    const runtime = await tableFixture(explicit);
    try {
      await edit(runtime, splice("column", "insert", 2));
      await edit(runtime, {kind: "table.convertToRange", tableId, hiddenHeaderPolicy: "reveal"});
      expect(runtime.snapshot().tables).toEqual({});
      expect(runtime.snapshot().object(objectId)?.chart).toEqual({type: "column", categorySource: {sheetId, range: range(1, 0, 3, 0)}, series: [
        {valuesSource: line(1), name: "Revenue"}, {valuesSource: line(4), name: "Profit"}, {valuesSource: line(3), name: "Costs", style: {line: {width: 3}}},
      ]});
      expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
      expect(runtime.snapshot().chartData(objectId)?.categories.map(c => c.text)).toEqual(["Jan", "Feb", "Mar"]);
    } finally {runtime.dispose();}
  });
  it(`table removal retires sourceLine entries while keeping cells (${mode})`, async () => {
    const runtime = await tableFixture(explicit);
    try {
      await edit(runtime, {kind: "table.delete", tableIds: [tableId]});
      expect(runtime.snapshot().tables).toEqual({});
      expect(runtime.snapshot().object(objectId)?.chart).toEqual({type: "column", series: []});
      expect(runtime.snapshot().chartData(objectId)).toBeNull();
      expect(runtime.snapshot().chartSeriesDefinitions(objectId)?.series).toEqual([]);
      expect([1, 2, 3].map(row => [0, 1, 2, 3].map(col => runtime.snapshot().cell(sheetId, {row, col})?.input)))
        .toEqual([["Jan", "10", "4", "6"], ["Feb", "20", "6", "14"], ["Mar", "30", "8", "22"]]);
    } finally {runtime.dispose();}
  });
  it(`table header visibility preserves rows-oriented series roles (${mode})`, async () => {
    const runtime = await tableFixture(explicit, true);
    try {
      for (const showHeaderRow of [false, true]) {
        await edit(runtime, {kind: "table.setStyle", tableId, options: {showHeaderRow}});
        expect(runtime.snapshot().tables[tableId].hasHeaders).toBe(true);
        expect(runtime.snapshot().tables[tableId].style?.showHeaderRow).toBe(showHeaderRow);
        expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(1, true), line(3, true), line(2, true)]);
        expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
        expect(runtime.snapshot().chartData(objectId)?.categories.map(c => c.text)).toEqual(["Jan", "Feb", "Mar"]);
      }
    } finally {runtime.dispose();}
  });
}
it("table column resize leaves lines dormant then resolves their original cells", async () => {
  const runtime = await tableFixture();
  try {
    await edit(runtime, {kind: "table.resizeColumns", tableId, columns: 2, totalsContentPolicy: "reject"});
    expect(values(runtime)).toEqual([[10, 20, 30]]);
    expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(1), line(3), line(2)]);
    await edit(runtime, {kind: "table.resizeColumns", tableId, columns: 4, totalsContentPolicy: "reject"});
    expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
    expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(1), line(3), line(2)]);
  } finally {runtime.dispose();}
});
it.each([false, true])("table totals toggles preserve line identities (includeTotals=%s)", async includeTotals => {
  const runtime = await tableFixture(false, false, includeTotals);
  try {
    await edit(runtime, {kind: "table.setTotalsVisible", tableId, visible: true});
    expect(values(runtime)).toEqual(includeTotals ? [[10, 20, 30, null], [6, 14, 22, null], [4, 6, 8, null]] : [[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
    await edit(runtime, {kind: "cells.write", sheetId, writes: [{row: 4, col: 1, input: "60"}, {row: 4, col: 2, input: "18"}, {row: 4, col: 3, input: "42"}]});
    expect(values(runtime)).toEqual(includeTotals ? [[10, 20, 30, 60], [6, 14, 22, 42], [4, 6, 8, 18]] : [[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
    await edit(runtime, {kind: "table.setTotalsVisible", tableId, visible: false});
    expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
    expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(1), line(3), line(2)]);
  } finally {runtime.dispose();}
});
it("table growth to ten rows re-anchors lines when the original three rows are deleted", async () => {
  const runtime = await tableFixture();
  try {
    await edit(runtime, {kind: "cells.write", sheetId, writes: [
      ["Apr", "40", "10", "30"], ["May", "50", "12", "38"], ["Jun", "60", "14", "46"], ["Jul", "70", "16", "54"],
      ["Aug", "80", "18", "62"], ["Sep", "90", "20", "70"], ["Oct", "100", "22", "78"],
    ].flatMap((row, index) => row.map((input, col) => ({row: index + 4, col, input})))});
    await edit(runtime, {kind: "table.resizeRows", tableId, bodyRows: 10, newRowsPolicy: "preserve", totalsContentPolicy: "reject"});
    expect(values(runtime)).toEqual([[10, 20, 30, 40, 50, 60, 70, 80, 90, 100], [6, 14, 22, 30, 38, 46, 54, 62, 70, 78], [4, 6, 8, 10, 12, 14, 16, 18, 20, 22]]);
    expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(1), line(3), line(2)]);
    await edit(runtime, splice("row", "delete", 1, 3));
    expect(runtime.snapshot().tables[tableId].range).toEqual(range(0, 0, 7, 3));
    expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(1, false, 1, 1), line(3, false, 1, 1), line(2, false, 1, 1)]);
    expect(values(runtime)).toEqual([[40, 50, 60, 70, 80, 90, 100], [30, 38, 46, 54, 62, 70, 78], [10, 12, 14, 16, 18, 20, 22]]);
  } finally {runtime.dispose();}
});
for (const rows of [false, true]) {
  const axis = rows ? "row" : "column", category = rows ? "column" : "row";
  it(`projects ${rows ? "rows" : "columns"} series through inserts without plotting the new line`, async () => {
    for (const [index, coords] of [[2, [1, 4, 3]], [0, [2, 4, 3]], [4, [1, 3, 2]], [1, [2, 4, 3]]] as const) {
      const runtime = await fixture(rows);
      await edit(runtime, splice(axis, "insert", index));
      expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
      expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual(coords.map(c => line(c, rows)));
      expect(runtime.snapshot().chartData(objectId)?.series.map(s => s.name)).toEqual(["Revenue", "Profit", "Costs"]);
      expect(runtime.snapshot().chartData("object-2")?.series).toHaveLength(index === 0 || index === 4 ? 3 : 4);
      expect(values(runtime, "object-2")).toEqual(index === 1
        ? [[null, null, null], [10, 20, 30], [4, 6, 8], [6, 14, 22]]
        : index === 2 ? [[10, 20, 30], [null, null, null], [4, 6, 8], [6, 14, 22]]
          : [[10, 20, 30], [4, 6, 8], [6, 14, 22]]);
      const object = runtime.snapshot().object(objectId)!;
      await edit(runtime, {kind: "chart.create", definition: {sheetId, name: "Insertion oracle", zIndex: 3, anchor: object.anchor,
        chart: {type: "column", series: coords.map((coordinate, i) => ({name: ["Revenue", "Profit", "Costs"][i], valuesSource: line(coordinate, rows)}))}}});
      expect(values(runtime, "object-3")).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
      expect(runtime.snapshot().chartData(objectId)?.series.map(series => ({name: series.name, points: series.points})))
        .toEqual(runtime.snapshot().chartData("object-3")?.series.map(series => ({name: series.name, points: series.points})));
      runtime.dispose();
    }
  });
  it(`drops deleted ${rows ? "row" : "column"} series and preserves empty authored lists`, async () => {
    for (const [index, count, expected] of [[2, 1, [[10, 20, 30], [6, 14, 22]]], [2, 2, [[10, 20, 30]]], [1, 3, []]] as const) {
      const runtime = await fixture(rows);
      await edit(runtime, splice(axis, "delete", index, count));
      expect(values(runtime)).toEqual(expected);
      expect(runtime.snapshot().object(objectId)?.chart?.series).toHaveLength(expected.length);
      if (!expected.length) expect(runtime.snapshot().object(objectId)?.chart?.series).toEqual([]);
      runtime.dispose();
    }
  });
  it(`keeps ${rows ? "row" : "column"} identities during category growth, shrink and complete deletion`, async () => {
    const runtime = await fixture(rows);
    await edit(runtime, splice(category, "insert", 2));
    expect(values(runtime)).toEqual([[10, null, 20, 30], [6, null, 14, 22], [4, null, 6, 8]]);
    await edit(runtime, splice(category, "delete", 2));
    expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
    await edit(runtime, splice(category, "delete", 1, 3));
    expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(1, rows, 1, 1), line(3, rows, 1, 1), line(2, rows, 1, 1)]);
    expect(values(runtime)).toEqual([[null], [null], [null]]);
    runtime.dispose();
  });
}
it("retains data lines when deleting the category line changes roles", async () => {
  const runtime = await fixture();
  await edit(runtime, splice("column", "delete", 0));
  expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(0), line(2), line(1)]);
  expect(values(runtime)).toEqual([[6, 14, 22], [4, 6, 8]]);
  runtime.dispose();
});
it("moves the entire source and matches freshly authored explicit vectors", async () => {
  const runtime = await fixture();
  await edit(runtime, {kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: range(0, 0, 3, 3), targetStart: {row: 6, col: 5}});
  expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
  expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([
    {sheetId, range: range(7, 6, 9, 6)}, {sheetId, range: range(7, 8, 9, 8)}, {sheetId, range: range(7, 7, 9, 7)},
  ]);
  const object = runtime.snapshot().object(objectId)!;
  expect((await runtime.execute({kind: "chart.create", definition: {sheetId: object.sheetId, name: "Oracle", zIndex: object.zIndex, anchor: object.anchor, chart: {type: "column", series: [
    {name: "Revenue", valuesSource: {sheetId, range: range(7, 6, 9, 6)}},
    {name: "Profit", valuesSource: {sheetId, range: range(7, 8, 9, 8)}},
    {name: "Costs", valuesSource: {sheetId, range: range(7, 7, 9, 7)}},
  ]}}})).status).toBe("committed");
  expect(values(runtime, "object-3")).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
  expect(runtime.snapshot().chartData(objectId)?.series.map(s => s.points)).toEqual(runtime.snapshot().chartData("object-3")?.series.map(s => s.points));
  runtime.dispose();
});
it("projects right/down cell inserts and deletes on complete source lanes", async () => {
  for (const rows of [false, true]) {
    const runtime = await fixture(rows), axis = rows ? "row" : "column";
    const shifted = rows ? range(2, 0, 2, 3) : range(0, 2, 3, 2);
    await edit(runtime, {kind: "range.shiftCells", sheetId, axis, operation: "insert", range: shifted});
    expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
    expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(1, rows), line(4, rows), line(3, rows)]);
    await edit(runtime, {kind: "range.shiftCells", sheetId, axis, operation: "delete", range: rows ? range(3, 0, 3, 3) : range(0, 3, 3, 3)});
    expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22]]);
    expect(runtime.snapshot().object(objectId)?.chart?.series).toHaveLength(2);
    runtime.dispose();
  }
});
it("duplicates line references onto the copied sheet and reads copied cells", async () => {
  const runtime = await fixture();
  await edit(runtime, {kind: "sheet.duplicate", sheetId, beforeSheetId: null});
  expect(runtime.snapshot().sheets).toHaveLength(2);
  const copy = Object.values(runtime.snapshot().document().sheetObjects).filter(o => o.kind === "chart" && o.sheetId === "sheet-2");
  expect(copy).toHaveLength(2);
  expect(copy[0].chart?.series?.map(s => s.sourceLine)).toEqual([
    {sheetId: "sheet-2", range: range(1, 1, 3, 1)}, {sheetId: "sheet-2", range: range(1, 3, 3, 3)}, {sheetId: "sheet-2", range: range(1, 2, 3, 2)},
  ]);
  await edit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 1, col: 1, input: "99"}]});
  expect(values(runtime, copy[0].id)).toEqual([[99, 20, 30], [6, 14, 22], [4, 6, 8]]);
  expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
  runtime.dispose();
});
it("handles cross-sheet named targets, dormant lines, detachment and source-sheet deletion", async () => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "sheet.create", name: "Host"})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 3}})).status).toBe("committed");
  const original = runtime.snapshot().object(objectId)!;
  expect((await runtime.execute({kind: "chart.update", objectId, definition: {name: original.name, zIndex: original.zIndex, anchor: original.anchor, sheetId: "sheet-2", chart: {...detachData<ChartDefinition["chart"]>(original.chart),
    source: {kind: "namedRange", name: "Data", orientation: "columns"}}}})).status).toBe("committed");
  await edit(runtime, splice("column", "insert", 2));
  expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
  await edit(runtime, {kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 2}});
  expect(values(runtime)).toEqual([[10, 20, 30]]);
  expect(runtime.snapshot().object(objectId)?.chart?.source).toEqual({kind: "namedRange", name: "Data", orientation: "columns"});
  expect(runtime.snapshot().object(objectId)?.chart?.series).toEqual([
    {sourceLine: line(1), name: "Revenue"}, {sourceLine: line(4), name: "Profit"}, {sourceLine: line(3), name: "Costs", style: {line: {width: 3}}},
  ]);
  await edit(runtime, splice("column", "insert", 2));
  expect(values(runtime)).toEqual([[10, 20, 30]]);
  await edit(runtime, {kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 5}});
  expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
  expect(runtime.snapshot().object(objectId)?.chart?.series?.map(spec => spec.sourceLine)).toEqual([line(1), line(5), line(4)]);
  await edit(runtime, {kind: "name.setFormula", name: "Data", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=1+2"});
  expect(runtime.snapshot().object(objectId)?.chart?.source).toBeUndefined();
  expect(runtime.snapshot().object(objectId)?.chart).toEqual({type: "column", series: []});
  expect(values(runtime)).toEqual([]);
  await edit(runtime, {kind: "sheet.delete", sheetId});
  expect(runtime.snapshot().object(objectId)?.chart?.series).toEqual([]);
  expect(runtime.snapshot().object(objectId)?.chart?.source).toBeUndefined();
  runtime.dispose();
});
it("keeps multi-area series through gap and member inserts", async () => {
  const runtime = await fixture(), object = runtime.snapshot().object(objectId)!;
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [["Costs", "Profit"], ["4", "6"], ["6", "14"], ["8", "22"]].flatMap((row, r) => row.map((input, c) => ({row: r, col: c + 5, input})))})).status).toBe("committed");
  expect((await runtime.execute({kind: "chart.update", objectId, definition: {sheetId: object.sheetId, name: object.name, zIndex: object.zIndex, anchor: object.anchor, chart: {...detachData<ChartDefinition["chart"]>(object.chart),
    source: {kind: "range", sheetId, orientation: "columns", areas: [range(0, 0, 3, 1), range(0, 5, 3, 6)]},
    series: [{sourceLine: line(1), name: "Revenue"}, {sourceLine: line(6), name: "Profit"}, {sourceLine: line(5), name: "Costs"}]}}})).status).toBe("committed");
  await edit(runtime, splice("column", "insert", 3));
  expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
  await edit(runtime, splice("column", "insert", 7));
  expect(values(runtime)).toEqual([[10, 20, 30], [6, 14, 22], [4, 6, 8]]);
  expect(runtime.snapshot().object(objectId)?.chart?.series?.map(s => s.sourceLine)).toEqual([line(1), line(8), line(6)]);
  runtime.dispose();
});
it("rejects ordinary ordinals and coordinate duplicates while preserving exempt identities", async () => {
  const runtime = await fixture(), document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  const chart = document.sheetObjects[objectId].chart;
  chart.series = [{sourceIndex: 0}];
  expect(loadWorkbookRuntime(document, {}, () => {}).status).toBe("rejected");
  chart.series = [{sourceLine: line(1)}, {sourceLine: line(1, false, 2, 2)}];
  expect(loadWorkbookRuntime(document, {}, () => {}).status).toBe("rejected");
  for (const exempt of [{type: "bubble"}, {source: {...chart.source, layout: "bubble"}}]) {
    const next = JSON.parse(JSON.stringify(document)); Object.assign(next.sheetObjects[objectId].chart, exempt);
    next.sheetObjects[objectId].chart.series = [{sourceIndex: 0}];
    const loaded = loadWorkbookRuntime(next, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") loaded.runtime.dispose();
    next.sheetObjects[objectId].chart.series = [{sourceLine: line(1)}];
    expect(loadWorkbookRuntime(next, {}, () => {}).status).toBe("rejected");
  }
  runtime.dispose();
});

it("leaves the chart object and data identical when editing another sheet", async () => {
  const runtime = await fixture();
  await edit(runtime, {kind: "sheet.create", name: "B"});
  const before = runtime.snapshot();
  await edit(runtime, {kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "column", operation: "insert", index: 2, count: 1});
  expect(runtime.snapshot().document().sheetObjects[objectId]).toBe(before.document().sheetObjects[objectId]);
  expect(runtime.snapshot().chartData(objectId)).toEqual(before.chartData(objectId));
  runtime.dispose();
});
it("deletes a range source sheet and persists literal detached source and empty entries", async () => {
  const runtime = await fixture();
  await edit(runtime, {kind: "sheet.create", name: "Host"});
  const object = runtime.snapshot().object(objectId)!;
  await edit(runtime, {kind: "chart.update", objectId, definition: {sheetId: "sheet-2", name: object.name, anchor: object.anchor,
    zIndex: object.zIndex, chart: detachData<ChartDefinition["chart"]>(object.chart)}});
  await edit(runtime, {kind: "sheet.delete", sheetId});
  expect(runtime.snapshot().sheets).toHaveLength(1);
  expect(Object.keys(runtime.snapshot().document().sheetObjects)).toEqual([objectId]);
  expect(runtime.snapshot().object(objectId)?.chart).toEqual({type: "column", series: []});
  expect(runtime.snapshot().chartData(objectId)).toBeNull();
  runtime.dispose();
});
it("loads pivot ordinals with an attached or detached source", async () => {
  const runtime = await fixture();
  await edit(runtime, {kind: "pivot.create", name: "Summary", sheetId, anchor: {row: 15, col: 0},
    source: {kind: "range", sheetId, range: range(0, 0, 3, 3), fieldIds: ["month", "sales", "costs", "profit"]},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}});
  const object = runtime.snapshot().object(objectId)!;
  await edit(runtime, {kind: "chart.update", objectId, definition: {sheetId, name: object.name, anchor: object.anchor, zIndex: object.zIndex,
    chart: {type: "column", pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "pivot-1", orientation: "columns"}, series: [{sourceIndex: 0}]}}});
  expect(values(runtime)).toEqual([[10, 20, 30]]);
  const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  delete document.sheetObjects[objectId].chart.source;
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  expect(loaded.runtime.snapshot().object(objectId)?.chart).toEqual({type: "column", pivotChart: true, series: [{sourceIndex: 0}]});
  expect(loaded.runtime.snapshot().chartData(objectId)).toBeNull();
  loaded.runtime.dispose(); runtime.dispose();
});

for (const rows of [false, true]) for (const shift of [false, true]) {
  it(`detaches ${rows ? "rows" : "columns"} lines when deleting the entire category span by ${shift ? "cell shift" : "structure"}`, async () => {
    const runtime = await fixture(rows), axis = rows ? "column" : "row";
    await edit(runtime, shift
      ? {kind: "range.shiftCells", sheetId, axis, operation: "delete", range: range(0, 0, 3, 3)}
      : splice(axis, "delete", 0, 4), {type: "column", series: []});
    expect(runtime.snapshot().chartData(objectId)).toBeNull();
    runtime.dispose();
  });
}

for (const rows of [false, true]) for (const removal of ["structure", "sheet"] as const) {
  it(`keeps explicit vectors independent when detaching ${rows ? "rows" : "columns"} source lines by ${removal}`, async () => {
    const runtime = await fixture(rows);
    await edit(runtime, {kind: "sheet.create", name: "Independent"});
    await edit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 1, col: 1, input: "99"}, {row: 2, col: 1, input: "100"}]});
    const object = runtime.snapshot().object(objectId)!;
    const independent = {name: "Independent", valuesSource: {sheetId: "sheet-2", range: range(1, 1, 2, 1)}};
    await edit(runtime, {kind: "chart.update", objectId, definition: {sheetId: removal === "sheet" ? "sheet-2" : sheetId, name: object.name, anchor: object.anchor, zIndex: object.zIndex,
      chart: {...detachData<ChartDefinition["chart"]>(object.chart), series: [...detachData<NonNullable<NonNullable<ChartDefinition["chart"]>["series"]>>(object.chart!.series!), independent]}}});
    await edit(runtime, removal === "sheet" ? {kind: "sheet.delete", sheetId} : splice(rows ? "column" : "row", "delete", 0, 4), {type: "column", series: [independent]});
    expect(values(runtime)).toEqual([[99, 100]]);
    runtime.dispose();
  });
}

for (const removal of ["name", "table column", "table"] as const) {
  it(`retires source-bound lines but keeps explicit values on ${removal} detachment`, async () => {
    const runtime = await fixture();
    await edit(runtime, {kind: "sheet.create", name: "Independent"});
    await edit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 1, col: 1, input: "99"}, {row: 2, col: 1, input: "100"}]});
    if (removal === "name") await edit(runtime, {kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 3}});
    else await edit(runtime, {kind: "table.create", sheetId, name: "Data", start: {row: 0, col: 0}, end: {row: 3, col: 3}, hasHeaders: true});
    const object = runtime.snapshot().object(objectId)!;
    const independent = {name: "Independent", valuesSource: {sheetId: "sheet-2", range: range(1, 1, 2, 1)}};
    await edit(runtime, {kind: "chart.update", objectId, definition: {sheetId, name: object.name, anchor: object.anchor, zIndex: object.zIndex,
      chart: {type: "column", source: removal === "name" ? {kind: "namedRange", name: "Data", orientation: "columns"}
        : {kind: "table", tableId: "table-1", orientation: "columns", columnIds: [runtime.snapshot().tables["table-1"].columns[1].id]},
      series: [{sourceLine: line(1), name: "Revenue"}, independent]}}});
    await edit(runtime, removal === "name" ? {kind: "name.setFormula", name: "Data", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=1+2"}
      : removal === "table" ? {kind: "table.delete", tableIds: ["table-1"]}
        : {kind: "table.resizeColumns", tableId: "table-1", columns: 1, totalsContentPolicy: "reject"}, {type: "column", series: [independent]});
    expect(values(runtime)).toEqual([[99, 100]]);
    runtime.dispose();
  });
}

it.each([{areas: [range(1, 1)]}, {areas: [range(1, 1), range(3, 1)]}])("rejects sourceLine areas at the document boundary (%j)", async ({areas}) => {
  const runtime = await fixture(), document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  document.sheetObjects[objectId].chart.series = [{sourceLine: {sheetId, areas}}];
  expect(loadWorkbookRuntime(document, {}, () => {}).status).toBe("rejected");
  runtime.dispose();
});
it("does not resolve a cross-sheet candidate with no real point on the identity sheet", async () => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "sheet.create", name: "Other"})).status).toBe("committed");
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "Apr"}, {row: 0, col: 1, input: "40"}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setFormula", sheetId, name: "AcrossSheets", baseCell: {row: 0, col: 0},
    refersTo: "=('Sheet1'!$A$1:$C$2,'Other'!$A$1:$B$1)"})).status).toBe("committed");
  const object = runtime.snapshot().object(objectId)!;
  await edit(runtime, {kind: "chart.update", objectId, definition: {sheetId, name: object.name, zIndex: object.zIndex, anchor: object.anchor,
    chart: {type: "column", source: {kind: "namedRange", name: "AcrossSheets", orientation: "columns"}, series: [
      {sourceLine: {sheetId: "sheet-2", range: range(0, 2)}, name: "Dormant"},
      {sourceLine: {sheetId: "sheet-2", range: range(0, 1)}},
    ]}}});
  expect(runtime.snapshot().chartSeriesDefinitions(objectId)?.sourceSeries?.map(series => [series.sourceIndex, series.name, series.sourceLines]))
    .toEqual([[0, "Sales", [line(1, false, 1, 1), {sheetId: "sheet-2", range: range(0, 1)}]], [1, "Costs", [line(2, false, 1, 1)]]]);
  expect(runtime.snapshot().chartSeriesDefinitions(objectId)?.seriesNames).toEqual(["Dormant", "Sales"]);
  expect(runtime.snapshot().chartData(objectId)?.series.map(series => [series.name, series.points.map(point => point.y.numericValue)]))
    .toEqual([["Sales", [10, 40]]]);
  const definitions = runtime.snapshot().chartSeriesDefinitions(objectId)!;
  expect(resolveChartSeriesSource({sourceLine: {sheetId: "sheet-2", range: range(0, 2)}}, definitions.sourceSeries, "columns")).toBeUndefined();
  expect(resolveChartSeriesSource({sourceLine: {sheetId: "sheet-2", range: range(0, 1)}}, definitions.sourceSeries, "columns")?.sourceIndex).toBe(0);
  runtime.dispose();
});

it.each(["projection", "move"] as const)("shared %s walker retires multi-area source lines after they split", walker => {
  const objects = {"object-1": {id: objectId, kind: "chart" as const, sheetId, name: "Chart", zIndex: 1,
    anchor: {cell: {row: 8, col: 8}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {type: "column" as const,
      source: {kind: "range" as const, sheetId, orientation: "columns" as const, areas: [range(0, 0, 3, 1), range(0, 3, 1, 3), range(3, 3)]},
      series: [{sourceLine: line(1), name: "Revenue"}, {sourceLine: {sheetId, areas: [range(1, 3), range(3, 3)]}}]}}};
  const result = walker === "projection"
    ? prepareCellShiftChartReferences(objects, sheetId, new CellShift("insert", "col", 20, 3, 1, 3, 3), createUnmeteredBudget())
    : moveChartReferences(objects, {sourceSheetId: sheetId, targetSheetId: sheetId, targetSheetName: "Sheet1",
      bounds: {topLeft: {row: 3, col: 3}, bottomRight: {row: 3, col: 3}}, start: {row: 3, col: 6}}, createUnmeteredBudget());
  expect(Object.keys(result)).toEqual([objectId]);
  expect(result[objectId].chart).toEqual({type: "column",
    source: {kind: "range", sheetId, orientation: "columns", areas: [range(0, 0, 3, 1), range(0, 3, 1, 3), range(3, walker === "projection" ? 4 : 6)]},
    series: [{sourceLine: line(1), name: "Revenue"}],
  });
});
it("leaves source lines unresolved without orientation and reads malformed lines without throwing", () => {
  const sources = [{sourceIndex: 0, sourceLines: [line(1)]}];
  expect(resolveChartSeriesSource({sourceLine: line(1)}, sources)).toBeUndefined();
  expect(resolveChartMatrixSeries({sourceLine: line(1)}, null, createUnmeteredBudget())).toBeUndefined();
  expect(chartSourceLineIdentity({sheetId, areas: []}, "columns")).toBeUndefined();
  expect(chartSourceLineIdentity({sheetId, range: range(1, 1, 3, 2)}, "columns")).toBeUndefined();
  expect(resolveChartSeriesSource({sourceLine: {sheetId, areas: [range(1, 1), range(3, 2)]}}, sources, "columns")).toBeUndefined();
  expect(resolveChartSeriesSource({sourceLine: line(1)}, [{sourceIndex: 0, sourceLines: [{sheetId, areas: []}]}], "columns")).toBeUndefined();
});
