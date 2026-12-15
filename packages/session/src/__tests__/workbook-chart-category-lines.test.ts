import {expect, it} from "vitest";
import {createChartPointRenderViewModel} from "@msheet/charts";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookChartCategoryReadModel} from "../workbook-chart-category";
const sheetId = "sheet-1", objectId = "object-1";
const line = (row: number) => ({sheetId, range: {start: {row, col: 0}, end: {row, col: 1}}});
async function fixture() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Item\tValue\nA\t10\nB\t20\nC\t30\nD\t40");
  expect((await session.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 0,
    anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "pie",
      source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}},
      style: {palette: ["#ff0000", "#00ff00", "#0000ff", "#ffff00", "#00ffff"]}}}})).status).toBe("committed");
  for (const [categoryIndex, color] of [[1, "#112233"], [2, "#445566"]] as const)
    expect((await session.execute({kind: "session.setChartCategoryColor", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, categoryIndex, color})).status).toBe("committed");
  return session;
}
const items = (session: ReturnType<typeof createWorkbookSession>) => getWorkbookChartCategoryReadModel(session.snapshot(), objectId)!.items.map(item => [item.name, item.color]);
function legend(session: ReturnType<typeof createWorkbookSession>) {
  const chart = session.snapshot().workbook.object(objectId)?.chart;
  return createChartPointRenderViewModel({data: session.snapshot().workbook.chartData(objectId), chart: {type: chart?.type, categoryStyles: chart?.categoryStyles, style: chart?.style}, fallbackTitle: "Chart"})
    .legendItems.map(item => [item.name, item.color]);
}

it("slice colors stay on their categories through row insertion and deletion, with exact history", async () => {
  const session = await fixture();
  try {
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: line(2), color: "#112233"}, {sourceLine: line(3), color: "#445566"}]);
    expect(legend(session)).toEqual([["A", "#ff0000"], ["B", "#112233"], ["C", "#445566"], ["D", "#ffff00"]]);
    const colored = session.snapshot().workbook.document();
    expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 2, count: 1})).status).toBe("committed");
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "X"}, {row: 2, col: 1, input: "50"}]});
    expect(items(session)).toEqual([["A", "#ff0000"], ["X", "#00ff00"], ["B", "#112233"], ["C", "#445566"], ["D", "#00ffff"]]);
    expect(legend(session)).toEqual([["A", "#ff0000"], ["X", "#00ff00"], ["B", "#112233"], ["C", "#445566"], ["D", "#00ffff"]]);
    const inserted = session.snapshot().workbook.document();
    expect((await session.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 3, count: 1})).status).toBe("committed");
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: line(3), color: "#445566"}]);
    expect(legend(session)).toEqual([["A", "#ff0000"], ["X", "#00ff00"], ["C", "#445566"], ["D", "#ffff00"]]);
    // Editing a resolved category edits its own entry; a new one is added on the category's line.
    expect((await session.execute({kind: "session.setChartCategoryColor", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, categoryIndex: 2, color: "#abcdef"})).status).toBe("committed");
    expect((await session.execute({kind: "session.setChartCategoryColor", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, categoryIndex: 0, color: "#fedcba"})).status).toBe("committed");
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: line(3), color: "#abcdef"}, {sourceLine: line(1), color: "#fedcba"}]);
    expect((await session.execute({kind: "session.setChartCategoryColor", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, categoryIndex: 2, color: null})).status).toBe("committed");
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: line(1), color: "#fedcba"}]);
    for (let step = 0; step < 4; step++) await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(inserted);
    await session.undo(); await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(colored);
    expect(legend(session)).toEqual([["A", "#ff0000"], ["B", "#112233"], ["C", "#445566"], ["D", "#ffff00"]]);
    await session.redo(); await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(inserted);
  } finally {session.dispose();}
});

it("type changes keep line-keyed category styles, including through Bubble", async () => {
  const session = await fixture();
  try {
    const styles = session.snapshot().workbook.object(objectId)?.chart?.categoryStyles;
    for (const chartType of ["bubble", "doughnut", "pie"] as const) {
      expect((await session.execute({kind: "session.setChartType", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, chartType})).status).toBe("committed");
      expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toEqual(styles);
    }
    expect(items(session)).toEqual([["A", "#ff0000"], ["B", "#112233"], ["C", "#445566"], ["D", "#ffff00"]]);
  } finally {session.dispose();}
});

it("a source edit drops lines outside the new source, and regrowing the range does not revive them", async () => {
  const session = await fixture();
  try {
    const target = () => ({sheetId, objectId, expectedRevision: session.snapshot().workbook.revision});
    expect((await session.execute({...target(), kind: "session.setChartSourceRange", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}})).status).toBe("committed");
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: line(2), color: "#112233"}]);
    expect(items(session)).toEqual([["A", "#ff0000"], ["B", "#112233"]]);
    // C's old cells are no longer referenced, so moving onto them succeeds.
    expect((await session.execute({kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId,
      sourceRange: {start: {row: 6, col: 0}, end: {row: 6, col: 1}}, targetStart: {row: 3, col: 0}})).status).toBe("committed");
    expect((await session.execute({...target(), kind: "session.setChartSourceRange", range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}})).status).toBe("committed");
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: line(2), color: "#112233"}]);
    expect(items(session)).toEqual([["A", "#ff0000"], ["B", "#112233"], ["3", "#0000ff"], ["D", "#ffff00"]]);
  } finally {session.dispose();}
});

it("an orientation flip or a source reset clears category lines", async () => {
  const session = await fixture();
  try {
    const target = () => ({sheetId, objectId, expectedRevision: session.snapshot().workbook.revision});
    expect((await session.execute({...target(), kind: "session.setChartSourceOrientation", orientation: "rows"})).status).toBe("committed");
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toBeUndefined();
    await session.undo();
    expect((await session.execute({...target(), kind: "session.setChartSource", source: null})).status).toBe("committed");
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toBeUndefined();
  } finally {session.dispose();}
});

async function pivotPieFixture(source: "range" | "pivot") {
  const session = createWorkbookSession({rows: 30, cols: 12}, () => {});
  await session.pasteText("Region\tSales\nEast\t10\nWest\t20\nNorth\t30");
  expect(await session.execute({kind: "pivot.create", sheetId, name: "Report", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sum", summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
  const pivotTableId = Object.keys(session.snapshot().workbook.document().pivotTables)[0];
  expect((await session.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 0,
    anchor: {cell: {row: 10, col: 0}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "pie",
      source: source === "pivot" ? {kind: "pivotTableResult", pivotTableId, orientation: "columns"}
        : {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}}}}})).status).toBe("committed");
  return {session, pivotTableId};
}
const objectColors = (session: ReturnType<typeof createWorkbookSession>) => getWorkbookChartCategoryReadModel(session.snapshot(), objectId)!.items.map(item => [item.name, item.color]);

it("an ordinary pie on a PivotTable result takes positional slice colors that survive reload and history", async () => {
  const {session} = await pivotPieFixture("pivot");
  try {
    const names = objectColors(session).map(([name]) => name);
    expect(names.length).toBeGreaterThan(1);
    const before = session.snapshot().workbook.document();
    expect((await session.execute({kind: "session.setChartCategoryColor", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, categoryIndex: 1, color: "#112233"})).status).toBe("committed");
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toEqual([{}, {color: "#112233"}]);
    expect(objectColors(session)[1]).toEqual([names[1], "#112233"]);
    const after = session.snapshot().workbook.document();
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    expect(loaded.runtime.snapshot().document()).toEqual(after);
    expect(loaded.runtime.snapshot().chartData(objectId, "unfiltered")?.categories[1]?.presentationIndex).toBe(1);
    loaded.runtime.dispose();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});

it("switching a pie from a range to a PivotTable result clears its category lines", async () => {
  const {session, pivotTableId} = await pivotPieFixture("range");
  try {
    expect((await session.execute({kind: "session.setChartCategoryColor", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, categoryIndex: 1, color: "#112233"})).status).toBe("committed");
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: line(2), color: "#112233"}]);
    expect((await session.execute({kind: "session.setChartSource", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision,
      source: {kind: "pivotTableResult", pivotTableId, orientation: "columns"}})).status).toBe("committed");
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toBeUndefined();
  } finally {session.dispose();}
});

it("a sourceless chart keeps its positional styles through a source reset", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.pasteText("10\n20");
    expect((await session.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "pie",
        series: [{valuesSource: {sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}}}], categoryStyles: [{}, {color: "#112233"}]}}})).status).toBe("committed");
    expect((await session.execute({kind: "session.setChartSource", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, source: null})).status).toBe("committed");
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toEqual([{}, {color: "#112233"}]);
  } finally {session.dispose();}
});

it("an orientation flip clears a single-cell line that would otherwise name the new sole category", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.pasteText("10\t20");
    const single = {sheetId, range: {start: {row: 0, col: 1}, end: {row: 0, col: 1}}};
    expect((await session.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {type: "pie",
        source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}},
        categoryStyles: [{sourceLine: single, color: "#112233"}]}}})).status).toBe("committed");
    expect(getWorkbookChartCategoryReadModel(session.snapshot(), objectId)!.items.map(item => item.color)).toEqual(["#112233"]);
    expect((await session.execute({kind: "session.setChartSourceOrientation", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, orientation: "rows"})).status).toBe("committed");
    expect(session.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toBeUndefined();
  } finally {session.dispose();}
});

/** Resolved slice colors survive edits that move labels or values off the source rows. */
async function expectColorsKept(session: ReturnType<typeof createWorkbookSession>, expected: readonly (readonly [string, string])[], authorIndex: number) {
  expect(items(session)).toEqual(expected);
  expect(legend(session)).toEqual(expected);
  expect((await session.execute({kind: "session.setChartCategoryColor", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, categoryIndex: authorIndex, color: "#abcdef"})).status).toBe("committed");
  expect(items(session)[authorIndex][1]).toBe("#abcdef");
}

it("A: adding a series elsewhere keeps doughnut slice colors and authoring", async () => {
  const session = await fixture();
  try {
    expect((await session.execute({kind: "session.setChartType", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision, chartType: "doughnut"})).status).toBe("committed");
    await session.execute({kind: "cells.write", sheetId, writes: [9, 10, 11, 12].map((row, index) => ({row, col: 3, input: String(index + 1)}))});
    expect((await session.execute({kind: "session.addChartSeries", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision,
      source: {sheetId, range: {start: {row: 9, col: 3}, end: {row: 12, col: 3}}}})).status).toBe("committed");
    expect(session.snapshot().workbook.chartData(objectId)?.series).toHaveLength(2);
    await expectColorsKept(session, [["A", "#ff0000"], ["B", "#112233"], ["C", "#445566"], ["D", "#ffff00"]], 3);
  } finally {session.dispose();}
});

it("B: moving category labels to other rows keeps pie slice colors and authoring", async () => {
  const session = await fixture();
  try {
    await session.execute({kind: "cells.write", sheetId, writes: ["W", "X", "Y", "Z"].map((input, index) => ({row: 10 + index, col: 0, input}))});
    expect((await session.execute({kind: "session.setChartCategorySource", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision,
      source: {sheetId, range: {start: {row: 10, col: 0}, end: {row: 13, col: 0}}}})).status).toBe("committed");
    await expectColorsKept(session, [["W", "#ff0000"], ["X", "#112233"], ["Y", "#445566"], ["Z", "#ffff00"]], 0);
  } finally {session.dispose();}
});

it("C: re-pointing series values to other rows keeps pie slice colors and authoring", async () => {
  const session = await fixture();
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [5, 6, 7, 8].map((input, index) => ({row: 10 + index, col: 1, input: String(input)}))});
    expect((await session.execute({kind: "session.setChartSeriesRange", sheetId, objectId, expectedRevision: session.snapshot().workbook.revision,
      seriesIndex: 0, role: "values", source: {sheetId, range: {start: {row: 10, col: 1}, end: {row: 13, col: 1}}}})).status).toBe("committed");
    expect(session.snapshot().workbook.chartData(objectId)?.series[0].points.map(point => point.y.numericValue)).toEqual([5, 6, 7, 8]);
    await expectColorsKept(session, [["A", "#ff0000"], ["B", "#112233"], ["C", "#445566"], ["D", "#ffff00"]], 3);
  } finally {session.dispose();}
});
