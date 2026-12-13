import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
const range = (r: number, c: number, er = r, ec = c) => ({start: {row: r, col: c}, end: {row: er, col: ec}});
/** A category line spans the label and value cells of one category. */
const rowLine = (row: number, start = 0, end = 1) => ({sheetId, range: range(row, start, row, end)});
const colLine = (col: number, start = 0, end = 1) => ({sheetId, range: range(start, col, end, col)});
type Runtime = ReturnType<typeof createWorkbookRuntime>;
async function fixture(rows = false, type: "pie" | "doughnut" = "pie") {
  const runtime = createWorkbookRuntime({rows: 30, cols: 30}, () => {});
  const matrix = [["Item", "Value"], ["A", "10"], ["B", "20"], ["C", "30"], ["D", "40"]];
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, c) => ({row: rows ? c : r, col: rows ? r : c, input})))})).status).toBe("committed");
  const line = rows ? colLine : rowLine;
  expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 1, anchor: {cell: {row: 12, col: 12}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {type, source: {kind: "range", sheetId, orientation: rows ? "rows" : "columns", range: rows ? range(0, 0, 1, 4) : range(0, 0, 4, 1)},
      categoryStyles: [{sourceLine: line(2), color: "#112233"}, {sourceLine: line(3), color: "#445566", line: {width: 2}}]}}})).status).toBe("committed");
  expect(colors(runtime)).toEqual([["A", null], ["B", "#112233"], ["C", "#445566"], ["D", null]]);
  return runtime;
}
/** The line a new style on each category would persist. */
function authoringLines(runtime: Runtime) {
  return runtime.snapshot().chartData(objectId, "unfiltered")!.categories.map(category => category.sourceLine);
}
/** Category text paired with the color of the authored entry the workbook resolved for it. */
function colors(runtime: Runtime, projection: "visible" | "unfiltered" = "unfiltered") {
  const snapshot = runtime.snapshot(), styles = snapshot.object(objectId)?.chart?.categoryStyles;
  return snapshot.chartData(objectId, projection)?.categories.map(category => [category.text,
    category.presentationIndex === undefined ? null : styles?.[category.presentationIndex]?.color ?? null]) ?? [];
}
const chartState = (runtime: Runtime) => ({chart: runtime.snapshot().object(objectId)?.chart, colors: colors(runtime), visible: colors(runtime, "visible")});
async function edit(runtime: Runtime, command: WorkbookCommand) {
  const before = runtime.snapshot(), beforeState = chartState(runtime), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot(), afterState = chartState(runtime);
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect(chartState(runtime)).toEqual(beforeState);
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  expect(chartState(runtime)).toEqual(afterState);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  expect(loaded.runtime.snapshot().document()).toEqual(after.document());
  expect(loaded.runtime.snapshot().object(objectId)?.chart).toEqual(afterState.chart);
  loaded.runtime.dispose();
}
const splice = (axis: "row" | "column", operation: "insert" | "delete", index: number, count = 1): WorkbookCommand => ({kind: "sheet.spliceAxis", sheetId, axis, operation, index, count});

// Excel 16.114.1 (Mac), probed 2026-11-02: inserting a row between A and B moves B's and C's
// point colors to dPt 2 and 3 (the new slice gets none); deleting B's row keeps only C's.
for (const rows of [false, true]) {
  const categoryAxis = rows ? "column" : "row", line = rows ? colLine : rowLine;
  it(`category styles follow their category through an insert inside the source (${rows ? "rows" : "columns"} orientation)`, async () => {
    const runtime = await fixture(rows);
    try {
      await edit(runtime, splice(categoryAxis, "insert", 2));
      expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([
        {sourceLine: line(3), color: "#112233"}, {sourceLine: line(4), color: "#445566", line: {width: 2}},
      ]);
      expect(colors(runtime)).toEqual([["A", null], ["2", null], ["B", "#112233"], ["C", "#445566"], ["D", null]]);
      await edit(runtime, {kind: "cells.write", sheetId, writes: [{row: rows ? 0 : 2, col: rows ? 2 : 0, input: "X"}, {row: rows ? 1 : 2, col: rows ? 2 : 1, input: "50"}]});
      expect(colors(runtime)).toEqual([["A", null], ["X", null], ["B", "#112233"], ["C", "#445566"], ["D", null]]);
    } finally {runtime.dispose();}
  });
  it(`deleting a styled category retires only its style (${rows ? "rows" : "columns"} orientation)`, async () => {
    const runtime = await fixture(rows);
    try {
      await edit(runtime, splice(categoryAxis, "delete", 2));
      expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: line(2), color: "#445566", line: {width: 2}}]);
      expect(colors(runtime)).toEqual([["A", null], ["C", "#445566"], ["D", null]]);
      await edit(runtime, splice(categoryAxis, "delete", 2));
      expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toBeUndefined();
      expect(colors(runtime)).toEqual([["A", null], ["D", null]]);
    } finally {runtime.dispose();}
  });
}

it("deleting a styled category through a cell shift retires its style and keeps the rest", async () => {
  const runtime = await fixture();
  try {
    await edit(runtime, {kind: "range.shiftCells", sheetId, axis: "row", operation: "delete", range: range(1, 0, 1, 1)});
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([
      {sourceLine: rowLine(1), color: "#112233"}, {sourceLine: rowLine(2), color: "#445566", line: {width: 2}},
    ]);
    expect(colors(runtime)).toEqual([["B", "#112233"], ["C", "#445566"], ["D", null]]);
    await edit(runtime, {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: range(1, 0, 1, 1)});
    expect(colors(runtime)).toEqual([["1", null], ["B", "#112233"], ["C", "#445566"], ["D", null]]);
  } finally {runtime.dispose();}
});

it("series-axis edits stretch or shrink category lines without changing their category", async () => {
  const runtime = await fixture();
  try {
    await edit(runtime, splice("column", "insert", 1));
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles?.map(style => style.sourceLine)).toEqual([rowLine(2, 0, 2), rowLine(3, 0, 2)]);
    expect(colors(runtime)).toEqual([["A", null], ["B", "#112233"], ["C", "#445566"], ["D", null]]);
    await edit(runtime, splice("column", "delete", 0, 2));
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles?.map(style => style.sourceLine)).toEqual([rowLine(2, 0, 0), rowLine(3, 0, 0)]);
    expect(colors(runtime)).toEqual([["1", null], ["2", "#112233"], ["3", "#445566"], ["4", null]]);
  } finally {runtime.dispose();}
});

it("hidden categories keep their resolved styles in both projections", async () => {
  const runtime = await fixture();
  try {
    await edit(runtime, {kind: "chart.update", objectId, definition: {...definition(runtime), chart: {...runtime.snapshot().object(objectId)!.chart!, dataOptions: {includeHiddenRows: false}} as never}});
    await edit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]});
    expect(colors(runtime, "visible")).toEqual([["A", null], ["C", "#445566"], ["D", null]]);
    expect(colors(runtime)).toEqual([["A", null], ["B", "#112233"], ["C", "#445566"], ["D", null]]);
  } finally {runtime.dispose();}
});

it("moving the whole source carries category lines; a partial move retires the split line", async () => {
  const runtime = await fixture();
  try {
    await edit(runtime, {kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: range(0, 0, 4, 1), targetStart: {row: 5, col: 3}});
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles?.map(style => style.sourceLine)).toEqual([rowLine(7, 3, 4), rowLine(8, 3, 4)]);
    expect(colors(runtime)).toEqual([["A", null], ["B", "#112233"], ["C", "#445566"], ["D", null]]);
    // A line outside the source stays dormant; moving part of it cannot keep one line.
    const chart = runtime.snapshot().object(objectId)!.chart!;
    await edit(runtime, {kind: "chart.update", objectId, definition: {...definition(runtime), chart: {...chart, categoryStyles: [...chart.categoryStyles!, {sourceLine: rowLine(20, 3, 4), color: "#778899"}]} as never}});
    expect(colors(runtime)).toEqual([["A", null], ["B", "#112233"], ["C", "#445566"], ["D", null]]);
    await edit(runtime, {kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: range(20, 4, 20, 4), targetStart: {row: 25, col: 20}});
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([
      {sourceLine: rowLine(7, 3, 4), color: "#112233"}, {sourceLine: rowLine(8, 3, 4), color: "#445566", line: {width: 2}},
    ]);  } finally {runtime.dispose();}
});

/** A table pie whose E style is left dormant when the table shrinks to A..C. */
async function shrunkTableFixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 30}, () => {});
  const matrix = [["Item", "Value"], ["A", "10"], ["B", "20"], ["C", "30"], ["D", "40"], ["E", "50"]];
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, c) => ({row: r, col: c, input})))})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.create", sheetId, name: "Data", start: {row: 0, col: 0}, end: {row: 5, col: 1}})).status).toBe("committed");
  expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 1, anchor: {cell: {row: 12, col: 12}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {type: "pie", source: {kind: "table", tableId: "table-1", orientation: "columns"},
      categoryStyles: [{sourceLine: rowLine(3), color: "#112233"}, {sourceLine: rowLine(5), color: "#445566"}]}}})).status).toBe("committed");
  await edit(runtime, {kind: "table.resizeRows", tableId: "table-1", bodyRows: 3, newRowsPolicy: "preserve", totalsContentPolicy: "reject"});
  expect(colors(runtime)).toEqual([["A", null], ["B", null], ["C", "#112233"]]);
  return runtime;
}

/** The same shrink through a named source: a table range cannot be moved partially. */
async function shrunkNameFixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 30}, () => {});
  const matrix = [["Item", "Value"], ["A", "10"], ["B", "20"], ["C", "30"], ["D", "40"], ["E", "50"]];
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, c) => ({row: r, col: c, input})))})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 0}, end: {row: 5, col: 1}})).status).toBe("committed");
  expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 1, anchor: {cell: {row: 12, col: 12}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {type: "pie", source: {kind: "namedRange", name: "Data", orientation: "columns"},
      categoryStyles: [{sourceLine: rowLine(3), color: "#112233"}, {sourceLine: rowLine(5), color: "#445566"}]}}})).status).toBe("committed");
  await edit(runtime, {kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  expect(colors(runtime)).toEqual([["A", null], ["B", null], ["C", "#112233"]]);
  return runtime;
}

it("a move that lands a line on a dormant line's coordinate keeps the first authored entry", async () => {
  const runtime = await shrunkNameFixture();
  try {
    await edit(runtime, {kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: range(0, 0, 3, 1), targetStart: {row: 2, col: 3}});
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: rowLine(5, 3, 4), color: "#112233"}]);
    expect(colors(runtime)).toEqual([["A", null], ["B", null], ["C", "#112233"]]);
  } finally {runtime.dispose();}
});

it("a cell shift that lands a line on another line's coordinate keeps the first authored entry", async () => {
  const runtime = await fixture();
  try {
    const chart = runtime.snapshot().object(objectId)!.chart!;
    await edit(runtime, {kind: "chart.update", objectId, definition: {...definition(runtime), chart: {...chart,
      categoryStyles: [...chart.categoryStyles!, {sourceLine: rowLine(1, 5, 6), color: "#778899"}]} as never}});
    await edit(runtime, {kind: "range.shiftCells", sheetId, axis: "row", operation: "delete", range: range(1, 0, 1, 1)});
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([
      {sourceLine: rowLine(1), color: "#112233"}, {sourceLine: rowLine(2), color: "#445566", line: {width: 2}},
    ]);
    expect(colors(runtime)).toEqual([["B", "#112233"], ["C", "#445566"], ["D", null]]);
  } finally {runtime.dispose();}
});

it("a move onto a dormant line's cells drops that line", async () => {
  const runtime = await shrunkTableFixture();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 8, input: "X"}, {row: 0, col: 9, input: "1"}]})).status).toBe("committed");
    await edit(runtime, {kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: range(0, 8, 0, 9), targetStart: {row: 5, col: 0}});
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: rowLine(3), color: "#112233"}]);
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})?.input).toBe("X");
  } finally {runtime.dispose();}
});

it("removing the source retires category lines with it", async () => {
  const runtime = await fixture();
  try {
    await edit(runtime, splice("row", "delete", 0, 5));
    expect(runtime.snapshot().object(objectId)?.chart?.source).toBeUndefined();
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toBeUndefined();
  } finally {runtime.dispose();}
});

it("deleting a sheet retires the dormant category lines on it", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Other"})).status).toBe("committed");
    const other = runtime.snapshot().sheets.find(sheet => sheet.id !== sheetId)!.id, chart = runtime.snapshot().object(objectId)!.chart!;
    await edit(runtime, {kind: "chart.update", objectId, definition: {...definition(runtime), chart: {...chart,
      categoryStyles: [...chart.categoryStyles!, {sourceLine: {sheetId: other, range: range(2, 0, 2, 1)}, color: "#778899"}]} as never}});
    await edit(runtime, {kind: "sheet.delete", sheetId: other});
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([
      {sourceLine: rowLine(2), color: "#112233"}, {sourceLine: rowLine(3), color: "#445566", line: {width: 2}},
    ]);
  } finally {runtime.dispose();}
});

it("deleting every cell of a category line along the series axis re-anchors it on its row", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 30}, () => {});
  try {
    const matrix = [["Item", "First", "Second"], ["A", "10", "11"], ["B", "20", "21"], ["C", "30", "31"]];
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, c) => ({row: r, col: c, input})))})).status).toBe("committed");
    // A Pie represents its first series, so its authored lines span the label and first value only.
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 1, anchor: {cell: {row: 12, col: 12}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "pie", source: {kind: "range", sheetId, orientation: "columns", range: range(0, 0, 3, 2)}, categoryStyles: [{sourceLine: rowLine(2), color: "#112233"}]}}})).status).toBe("committed");
    await edit(runtime, splice("column", "delete", 0, 2));
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: rowLine(2, 0, 0), color: "#112233"}]);
    expect(colors(runtime)).toEqual([["1", null], ["2", "#112233"], ["3", null]]);
  } finally {runtime.dispose();}
});

it("values authored on another sheet never decide a category, so its source label still does", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Values"})).status).toBe("committed");
    const other = runtime.snapshot().sheets.find(sheet => sheet.id !== sheetId)!.id;
    expect((await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 5, col: 1, input: "7"}, {row: 6, col: 1, input: "8"}]})).status).toBe("committed");
    const otherLine = (row: number) => ({sheetId: other, range: range(row, 1, row, 1)});
    await edit(runtime, {kind: "chart.update", objectId, definition: {...definition(runtime), chart: {type: "pie",
      source: {kind: "range", sheetId, orientation: "columns", range: range(0, 0, 2, 1)}, categorySource: {sheetId, range: range(1, 0, 2, 0)},
      series: [{valuesSource: {sheetId: other, range: range(5, 1, 6, 1)}}],
      categoryStyles: [{sourceLine: otherLine(5), color: "#112233"}, {sourceLine: rowLine(1, 0, 0), color: "#445566"}, {sourceLine: rowLine(2, 0, 0), color: "#778899"}, {sourceLine: otherLine(6), color: "#aabbcc"}]}}});
    expect(colors(runtime)).toEqual([["A", "#445566"], ["B", "#778899"]]);
  } finally {runtime.dispose();}
});

it.each([
  // New lines span only the category's cells inside the source.
  ["A: a series added outside the source", (chart: object) => ({...chart, type: "doughnut", series: [{sourceLine: colLine(1, 1, 4)}, {valuesSource: {sheetId, range: range(9, 3, 12, 3)}}]}), [0, 1]],
  ["B: category labels moved to other rows", (chart: object) => ({...chart, categorySource: {sheetId, range: range(10, 0, 13, 0)}}), [1, 1]],
  ["C: series values re-pointed to other rows", (chart: object) => ({...chart, series: [{valuesSource: {sheetId, range: range(10, 1, 13, 1)}}]}), [0, 0]],
] as const)("only source cells identify a category (%s)", async (_name, change, [start, end]) => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [9, 10, 11, 12, 13].flatMap(row => [
      {row, col: 0, input: `L${row}`}, {row, col: 1, input: String(row)}, {row, col: 3, input: String(row)}])})).status).toBe("committed");
    await edit(runtime, {kind: "chart.update", objectId, definition: {...definition(runtime), chart: change(runtime.snapshot().object(objectId)!.chart!) as never}});
    expect(colors(runtime).map(([, color]) => color)).toEqual([null, "#112233", "#445566", null]);
    expect(authoringLines(runtime)).toEqual([1, 2, 3, 4].map(row => rowLine(row, start, end)));
  } finally {runtime.dispose();}
});

it("a line repeated by a named source styles its first category only", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "name.setFormula", name: "Repeated", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=(Sheet1!$A$1:$B$5,Sheet1!$A$3:$B$4)"})).status).toBe("committed");
    await edit(runtime, {kind: "chart.update", objectId, definition: {...definition(runtime), chart: {...runtime.snapshot().object(objectId)!.chart!,
      source: {kind: "namedRange", name: "Repeated", orientation: "columns"}} as never}});
    expect(colors(runtime)).toEqual([["A", null], ["B", "#112233"], ["C", "#445566"], ["D", null], ["B", null], ["C", null]]);
  } finally {runtime.dispose();}
});

it("PivotCharts keep positional category styles and reject lines", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 30}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [["Region", "Value"], ["East", "10"], ["West", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
    expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId, anchor: {row: 0, col: 6},
      source: {kind: "range", sheetId, range: range(0, 0, 2, 1), fieldIds: ["region", "value"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "value", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
    const chart = {type: "pie" as const, pivotChart: true, source: {kind: "pivotTableResult" as const, pivotTableId: "pivot-1", orientation: "columns" as const}};
    const anchor = {cell: {row: 12, col: 12}, offsetX: 0, offsetY: 0, width: 300, height: 200};
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Lines", zIndex: 1, anchor, chart: {...chart, categoryStyles: [{sourceLine: rowLine(2), color: "#112233"}]}}})).status).toBe("rejected");
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pivot", zIndex: 1, anchor, chart: {...chart, categoryStyles: [{}, {color: "#112233"}]}}})).status).toBe("committed");
    expect(runtime.snapshot().chartData(objectId, "unfiltered")?.categories.map(category => [category.text, category.presentationIndex])).toEqual([["East", 0], ["West", 1]]);
    // A source change between positional charts keeps positional styles.
    await edit(runtime, {kind: "chart.update", objectId, definition: {sheetId, name: "Pivot", zIndex: 1, anchor,
      chart: {...chart, source: {...chart.source, orientation: "rows"}, categoryStyles: [{}, {color: "#112233"}]}}});
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([{}, {color: "#112233"}]);
  } finally {runtime.dispose();}
});

it("duplicating the sheet maps category lines onto the copied sheet", async () => {
  const runtime = await fixture();
  try {
    await edit(runtime, {kind: "sheet.duplicate", sheetId, beforeSheetId: null});
    const copy = Object.values(runtime.snapshot().document().sheetObjects).find(object => object.kind === "chart" && object.sheetId !== sheetId);
    expect(copy?.kind === "chart" ? copy.chart?.categoryStyles?.map(style => style.sourceLine?.sheetId) : undefined).toEqual([copy?.sheetId, copy?.sheetId]);
    expect(copy?.sheetId).not.toBe(sheetId);
    const data = runtime.snapshot().chartData(copy!.id, "unfiltered");
    expect(data?.categories.map(category => [category.text, category.presentationIndex])).toEqual([["A", undefined], ["B", 0], ["C", 1], ["D", undefined]]);
  } finally {runtime.dispose();}
});

it("table conversion turns resolved category lines into positional styles", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 30}, () => {});
  try {
    const matrix = [["Item", "Value"], ["A", "10"], ["B", "20"], ["C", "30"]];
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, c) => ({row: r, col: c, input})))})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "Data", start: {row: 0, col: 0}, end: {row: 3, col: 1}})).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 1, anchor: {cell: {row: 12, col: 12}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "pie", source: {kind: "table", tableId: "table-1", orientation: "columns"},
        categoryStyles: [{sourceLine: rowLine(3), color: "#445566"}, {sourceLine: rowLine(9), color: "#778899"}, {sourceLine: rowLine(1), color: "#112233"}]}}})).status).toBe("committed");
    expect(colors(runtime)).toEqual([["A", "#112233"], ["B", null], ["C", "#445566"]]);
    await edit(runtime, {kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    expect(runtime.snapshot().object(objectId)?.chart?.source).toBeUndefined();
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([{color: "#112233"}, {}, {color: "#445566"}]);
    expect(colors(runtime)).toEqual([["A", "#112233"], ["B", null], ["C", "#445566"]]);
  } finally {runtime.dispose();}
});

it("table conversion keeps styles on hidden and filtered categories at their raw positions", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 30}, () => {});
  try {
    const matrix = [["Item", "Value"], ["A", "10"], ["B", "20"], ["C", "30"], ["D", "40"]];
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, c) => ({row: r, col: c, input})))})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "Data", start: {row: 0, col: 0}, end: {row: 4, col: 1}})).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Pie", zIndex: 1, anchor: {cell: {row: 12, col: 12}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "pie", source: {kind: "table", tableId: "table-1", orientation: "columns"}, dataOptions: {includeHiddenRows: false, includeFilteredRows: false},
        categoryStyles: [{sourceLine: rowLine(4), color: "#445566"}, {sourceLine: rowLine(2), color: "#112233"}, {sourceLine: rowLine(3), color: "#778899"}]}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId: "table-1"}, criteria: {0: {type: "notEquals", value: "C"}}})).status).toBe("committed");
    expect(colors(runtime, "visible")).toEqual([["A", null], ["B", "#112233"], ["D", "#445566"]]);
    await edit(runtime, {kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([{}, {color: "#112233"}, {color: "#778899"}, {color: "#445566"}]);
    expect(colors(runtime)).toEqual([["A", null], ["B", "#112233"], ["C", "#778899"], ["D", "#445566"]]);
    expect(colors(runtime, "visible")).toEqual([["A", null], ["B", "#112233"], ["C", "#778899"], ["D", "#445566"]]);
  } finally {runtime.dispose();}
});

it("a source change keeps only lines that still style a category of the new source", async () => {
  const runtime = await fixture();
  try {
    const update = (source: object | undefined) => {
      const {source: _source, ...chart} = runtime.snapshot().object(objectId)!.chart!;
      return {kind: "chart.update" as const, objectId, definition: {...definition(runtime), chart: {...chart, ...(source ? {source} : {})} as never}};
    };
    // Row 2 (B) becomes the header row of A3:B5, so its line no longer names a category.
    await edit(runtime, update({kind: "range", sheetId, orientation: "columns", range: range(2, 0, 4, 1)}));
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: rowLine(3), color: "#445566", line: {width: 2}}]);
    await edit(runtime, update({kind: "range", sheetId, orientation: "columns", range: range(0, 0, 4, 1)}));
    expect(colors(runtime)).toEqual([["A", null], ["B", null], ["C", "#445566"], ["D", null]]);
    await edit(runtime, update({kind: "range", sheetId, orientation: "rows", range: range(0, 0, 4, 1)}));
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toBeUndefined();
  } finally {runtime.dispose();}
});

it("a source change with repeated lines keeps the first authored entry", async () => {
  const runtime = await fixture();
  try {
    const chart = runtime.snapshot().object(objectId)!.chart!;
    await edit(runtime, {kind: "chart.update", objectId, definition: {...definition(runtime), chart: {...chart,
      source: {kind: "range", sheetId, orientation: "columns", range: range(0, 0, 3, 1)},
      categoryStyles: [{sourceLine: rowLine(2), color: "#112233"}, {sourceLine: rowLine(2, 1, 1), color: "#445566"}]} as never}});
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: rowLine(2), color: "#112233"}]);
  } finally {runtime.dispose();}
});

it("a source reset clears category lines", async () => {
  const runtime = await fixture();
  try {
    const {source: _source, ...chart} = runtime.snapshot().object(objectId)!.chart!;
    await edit(runtime, {kind: "chart.update", objectId, definition: {...definition(runtime), chart: {...chart, series: [{valuesSource: {sheetId, range: range(1, 1, 4, 1)}}]} as never}});
    expect(runtime.snapshot().object(objectId)?.chart?.categoryStyles).toBeUndefined();
  } finally {runtime.dispose();}
});

it("rejects category styles whose identity does not match the chart class", async () => {
  const runtime = await fixture();
  try {
    const base = runtime.snapshot().object(objectId)!.chart!;
    const sourceless = {type: "pie" as const, series: [{valuesSource: {sheetId, range: range(1, 1, 4, 1)}}]};
    for (const chart of [
      {...base, categoryStyles: [{color: "#112233"}]},
      {...base, categoryStyles: [{sourceLine: rowLine(2), color: "#112233"}, {sourceLine: rowLine(2, 1, 1), color: "#445566"}]},
      {...base, categoryStyles: [{sourceLine: {sheetId, range: range(2, 0, 3, 1)}, color: "#112233"}]},
      {...base, categoryStyles: [{sourceLine: {sheetId, areas: [range(2, 0), range(2, 1)]}, color: "#112233"}]},
    ]) {
      const before = runtime.snapshot();
      expect((await runtime.execute({kind: "chart.update", objectId, definition: {...definition(runtime), chart: chart as never}})).status).toBe("rejected");
      expect(runtime.snapshot()).toBe(before);
    }
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "chart.create", definition: {...definition(runtime), chart: {...sourceless, categoryStyles: [{sourceLine: rowLine(2), color: "#112233"}]}}})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute({kind: "chart.create", definition: {...definition(runtime), chart: {...sourceless, categoryStyles: [{}, {color: "#112233"}]}}})).status).toBe("committed");
    expect(runtime.snapshot().chartData("object-2", "unfiltered")?.categories.map(category => [category.text, category.presentationIndex])).toEqual([["1", 0], ["2", 1], ["3", undefined], ["4", undefined]]);
  } finally {runtime.dispose();}
});

it("exposes each category's line for authoring and none for ordinal charts", async () => {
  const runtime = await fixture();
  try {
    expect(authoringLines(runtime)).toEqual([rowLine(1), rowLine(2), rowLine(3), rowLine(4)]);
    await edit(runtime, {kind: "chart.update", objectId, definition: {...definition(runtime), chart: {type: "pie", series: [{valuesSource: {sheetId, range: range(1, 1, 4, 1)}}]}}});
    expect(authoringLines(runtime)).toEqual([undefined, undefined, undefined, undefined]);
  } finally {runtime.dispose();}
});

it("doughnut categories resolve against every ring's cells", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 30}, () => {});
  try {
    const matrix = [["Item", "Plan", "Actual"], ["A", "10", "11"], ["B", "20", "21"], ["C", "30", "31"]];
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, c) => ({row: r, col: c, input})))})).status).toBe("committed");
    expect((await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Rings", zIndex: 1, anchor: {cell: {row: 12, col: 12}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "doughnut", source: {kind: "range", sheetId, orientation: "columns", range: range(0, 0, 3, 2)}, categoryStyles: [{sourceLine: rowLine(2, 0, 2), color: "#112233"}]}}})).status).toBe("committed");
    expect(runtime.snapshot().chartData(objectId, "unfiltered")?.categories.map(category => [category.text, category.presentationIndex]))
      .toEqual([["A", undefined], ["B", 0], ["C", undefined]]);
    expect(authoringLines(runtime)).toEqual([rowLine(1, 0, 2), rowLine(2, 0, 2), rowLine(3, 0, 2)]);
    await edit(runtime, splice("row", "insert", 1));
    expect(colors(runtime)).toEqual([["1", null], ["A", null], ["B", "#112233"], ["C", null]]);
  } finally {runtime.dispose();}
});

function definition(runtime: Runtime) {
  const object = runtime.snapshot().object(objectId)!;
  return {sheetId: object.sheetId, name: object.name, zIndex: object.zIndex, anchor: object.anchor};
}
