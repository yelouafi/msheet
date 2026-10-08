import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";

it("retains independent Scatter labels and trailing gaps when explicit roles are shorter or hidden", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, error => {throw error;});
  try {
    expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "Category"}, {row: 0, col: 1, input: "Base"},
      ...["A", "B", "C"].flatMap((input, index) => [{row: index + 1, col: 0, input}, {row: index + 1, col: 1, input: "1"}]),
      {row: 7, col: 3, input: "10"}, {row: 8, col: 3, input: "20"},
      {row: 7, col: 4, input: "100"}, {row: 8, col: 4, input: "200"},
    ]})).toMatchObject({status: "committed"});
    expect(await runtime.execute({kind: "chart.create", definition: {
      sheetId: "sheet-1", name: "Scatter", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "scatter", dataOptions: {includeHiddenRows: false},
        source: {kind: "range", sheetId: "sheet-1", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}},
        series: [{valuesSource: {sheetId: "sheet-1", range: {start: {row: 7, col: 3}, end: {row: 8, col: 3}}},
          xValuesSource: {sheetId: "sheet-1", range: {start: {row: 7, col: 4}, end: {row: 8, col: 4}}}}],
      },
    }})).toMatchObject({status: "committed"});
    const baseline = runtime.snapshot().chartData("object-1")!;
    expect(baseline.categories.map(category => category.text)).toEqual(["A", "B", "C"]);
    expect(baseline.series[0].points.map(point => point.index)).toEqual([0, 1]);
    const result = await runtime.execute({kind: "sheet.setAxisRangeVisibility", sheetId: "sheet-1", axis: "row", ranges: [{start: 7, end: 8}], hidden: true});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error("Expected hide commit");
    const hidden = runtime.snapshot().chartData("object-1")!;
    expect(hidden.categories).toEqual(baseline.categories);
    expect(hidden.series[0].points).toEqual([]);
    expect(runtime.snapshot().chartData("object-1", "unfiltered")).toEqual(baseline);
    expect(await runtime.restore(result.commit.history, "undo")).toMatchObject({status: "committed"});
    expect(runtime.snapshot().chartData("object-1")).toEqual(baseline);
    expect(await runtime.restore(result.commit.history, "redo")).toMatchObject({status: "committed"});
    expect(runtime.snapshot().chartData("object-1")).toEqual(hidden);
  } finally {runtime.dispose();}
});
