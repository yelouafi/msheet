import {createWorkbookRuntime} from "../src/index";

// Fixed fixture for repeated fresh-process comparisons. Timings exclude checks;
// the integrated table/Pivot/chart benchmark verifies every source/chart point.
const count = 10_000;
const runtime = createWorkbookRuntime({rows: count + 1, cols: 6}, error => {throw error;});
await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
  ...["Group", "Amount", "Double"].map((input, col) => ({row: 0, col, input})),
  ...Array.from({length: count}, (_, index) => [
    {row: index + 1, col: 0, input: `G${index % 20}`},
    {row: index + 1, col: 1, input: String(index + 1)},
    {row: index + 1, col: 2, input: String((index + 1) * 2)},
  ]).flat(),
]});
await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: count, col: 2}});
await runtime.execute({kind: "chart.create", definition: {sheetId: "sheet-1", name: "Chart", zIndex: 0,
  anchor: {cell: {row: 0, col: 4}, offsetX: 0, offsetY: 0, width: 300, height: 200},
  chart: {source: {kind: "table", tableId: "table-1", orientation: "columns"}}}});
const timings: number[] = [];
for (let index = 0; index < 10; index++) {
  const start = performance.now(), data = runtime.snapshot().chartData("object-1");
  timings.push(performance.now() - start);
  if (data?.categories.length !== count || data.series[1]?.points[count - 1]?.y.numericValue !== count * 2)
    throw Error("Incorrect chart");
}
console.log(JSON.stringify({records: count, readMs: timings}));
runtime.dispose();
