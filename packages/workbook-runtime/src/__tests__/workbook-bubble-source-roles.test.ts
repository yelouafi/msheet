import { expect, it } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime, type ChartDefinition } from "../index";
const sheetId = "sheet-1";
const rows = [["Label", "X", "Y", "Size"], ["A", "1", "10", "100"], ["B", "2", "20", "200"], ["C", "3", "30", "300"]];
const definition = (chart: ChartDefinition["chart"]): ChartDefinition => ({sheetId, name: "Bubble", zIndex: 0,
  anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart});

for (const orientation of ["columns", "rows"] as const) it(`infers immutable bubble roles before visibility in ${orientation} orientation`, async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: rows.flatMap((row, r) => row.map((input, c) => ({
    row: orientation === "columns" ? r : c, col: orientation === "columns" ? c : r, input,
  })))});
  const chart: NonNullable<ChartDefinition["chart"]> = {type: "bubble", source: {kind: "range", sheetId, orientation,
    range: {start: {row: 0, col: 0}, end: {row: 3, col: 3}}},
    dataOptions: {includeHiddenRows: false, includeHiddenColumns: false},
    series: [{sourceIndex: 0}, {sourceIndex: 1, name: "Revenue", color: "#abcdef"}, {sourceIndex: 2}]};
  expect((await runtime.execute({kind: "chart.create", definition: definition(chart)})).status).toBe("committed");
  const before = runtime.snapshot(), data = before.chartData("object-1")!;
  expect(data.series).toHaveLength(1);
  expect(data.series[0]).toMatchObject({name: "Revenue", sourceIndex: 1, presentationIndex: 1, color: "#abcdef"});
  expect(data.series[0].points.map(p => [p.index, p.x?.numericValue, p.y.numericValue, p.bubbleSize?.numericValue]))
    .toEqual([[0, 1, 10, 100], [1, 2, 20, 200], [2, 3, 30, 300]]);
  expect(data.series[0].points[1].x?.cell).toEqual({sheetId, row: orientation === "columns" ? 2 : 1, col: orientation === "columns" ? 1 : 2});
  const hidden = await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: orientation === "columns" ? "row" : "column", writes: [{index: 2, hidden: true}]});
  expect(runtime.snapshot().chartData("object-1")!.series[0].points.map(p => [p.index, p.x?.numericValue, p.y.numericValue, p.bubbleSize?.numericValue]))
    .toEqual([[0, 1, 10, 100], [2, 3, 30, 300]]);
  expect(before.chartData("object-1")).toEqual(data);
  if (hidden.status !== "committed") throw new Error("Expected hide");
  await runtime.restore(hidden.commit.history, "undo");
  expect(runtime.snapshot().chartData("object-1")).toEqual(data);
  const loaded = loadWorkbookRuntime(before.document(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected load");
  expect(loaded.runtime.snapshot().chartData("object-1")).toEqual(data);
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: orientation === "columns" ? "column" : "row", writes: [{index: 1, hidden: true}]});
  expect(runtime.snapshot().chartData("object-1")!.series).toEqual([]);
  expect(runtime.snapshot().chartSeriesDefinitions("object-1")!.implicitBubblePresentationIndex).toBe(1);
});

it("infers default roles but respects explicit bubble role overrides", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: rows.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  const source = {kind: "range" as const, sheetId, orientation: "columns" as const, range: {start: {row: 0, col: 0}, end: {row: 3, col: 3}}};
  await runtime.execute({kind: "chart.create", definition: definition({type: "bubble", source, seriesStyles: [{color: "#123456"}, {color: "#abcdef"}]})});
  expect(runtime.snapshot().chartData("object-1")!.series.map(s => [s.name, s.sourceIndex, s.presentationIndex, s.color])).toEqual([["Y", 1, 1, "#abcdef"]]);
  await runtime.execute({kind: "chart.create", definition: definition({type: "bubble", source, series: [{sourceIndex: 0,
    xValuesSource: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 3, col: 2}}}}]})});
  expect(runtime.snapshot().chartData("object-2")!.series[0].points.map(p => [p.y.numericValue, p.x?.numericValue])).toEqual([[1, 10], [2, 20], [3, 30]]);
});

for (const orientation of ["columns", "rows"] as const) for (const layout of ["numeric", "labelled", "headers"] as const) {
  it(`preserves direct ${layout} bubble samples in ${orientation} orientation`, async () => {
    const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
    const numeric = [["1", "10", "100"], ["2", "20", "200"]];
    const input = layout === "headers" ? [["X", "Y", "Size"], ...numeric]
      : layout === "labelled" ? [["A", "invalid", "10", "100"], ["B", "2", "20", "200"]] : numeric;
    await runtime.execute({kind: "cells.write", sheetId, writes: input.flatMap((row, r) => row.map((text, c) => ({
      row: orientation === "columns" ? r : c, col: orientation === "columns" ? c : r, input: text,
    })))});
    const end = orientation === "columns" ? {row: input.length - 1, col: input[0].length - 1} : {row: input[0].length - 1, col: input.length - 1};
    expect((await runtime.execute({kind: "chart.create", definition: definition({type: "bubble",
      source: {kind: "range", sheetId, orientation, range: {start: {row: 0, col: 0}, end}},
      dataOptions: {includeHiddenRows: false, includeHiddenColumns: false}})})).status).toBe("committed");
    const before = runtime.snapshot(), data = before.chartData("object-1")!;
    expect(data.series).toHaveLength(1);
    expect(data.series[0].name).toBe(layout === "headers" ? "Y" : "Series 1");
    expect(data.series[0].points.map(p => [p.index, p.x?.numericValue, p.y.numericValue, p.bubbleSize?.numericValue]))
      .toEqual([[0, layout === "labelled" ? null : 1, 10, 100], [1, 2, 20, 200]]);
    expect(data.categories.map(category => category.text)).toEqual(layout === "labelled" ? ["A", "B"] : ["1", "2"]);
    const first = layout === "headers" ? 1 : 0;
    expect(data.series[0].points[0].y.cell).toEqual({sheetId,
      row: orientation === "columns" ? first : layout === "labelled" ? 2 : 1,
      col: orientation === "columns" ? layout === "labelled" ? 2 : 1 : first});
    await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: orientation === "columns" ? "row" : "column", writes: [{index: first, hidden: true}]});
    expect(runtime.snapshot().chartData("object-1")!.series[0].points.map(p => p.index)).toEqual([1]);
    expect(before.chartData("object-1")).toEqual(data);
    const loaded = loadWorkbookRuntime(before.document(), {}, () => {});
    if (loaded.status !== "loaded") throw new Error("Expected load");
    expect(loaded.runtime.snapshot().chartData("object-1")).toEqual(data);
  });
}
