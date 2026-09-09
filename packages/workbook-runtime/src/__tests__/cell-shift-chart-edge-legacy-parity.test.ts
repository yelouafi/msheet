import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type ChartRangeReference, type ChartSheetObjectSpec} from "../index";
const sheetId = "sheet-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
}
// The replacement has no separate canInsertCells API. Validate the same semantic
// command against a detached reconstructed runtime to prove the dry-run outcome.
async function canApply(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {return (await loaded.runtime.execute(command)).status === "committed";} finally {loaded.runtime.dispose();}
}
type ChartCellReference = {sheetId: string; cell: {row: number; col: number}};
const chartOverflowReferenceSlots: Array<{
  name: string;
  chart: (
    range: ChartRangeReference,
    cell: ChartCellReference,
    safeRange: ChartRangeReference,
  ) => ChartSheetObjectSpec;
}> = [
  {
    name: "source",
    chart: (range) => ({
      source: { kind: "range", orientation: "columns", ...range },
    }),
  },
  { name: "categorySource", chart: (range) => ({ categorySource: range }) },
  {
    name: "series.nameSource",
    chart: (_range, cell, safeRange) => ({
      series: [{ nameSource: cell, valuesSource: safeRange }],
    }),
  },
  {
    name: "series.valuesSource",
    chart: (range) => ({ series: [{ valuesSource: range }] }),
  },
  {
    name: "series.xValuesSource",
    chart: (range, _cell, safeRange) => ({
      series: [{ valuesSource: safeRange, xValuesSource: range }],
    }),
  },
  {
    name: "series.bubbleSizeSource",
    chart: (range, _cell, safeRange) => ({
      series: [{
        valuesSource: safeRange,
        xValuesSource: safeRange,
        bubbleSizeSource: range,
      }],
    }),
  },
  { name: "titleOptions.source", chart: (_range, cell) => ({ titleOptions: { source: cell } }) },
  {
    name: "axes.primaryCategory.title.source",
    chart: (_range, cell) => ({
      axes: { primaryCategory: { title: { source: cell } } },
    }),
  },
  {
    name: "axes.primaryValue.title.source",
    chart: (_range, cell) => ({
      axes: { primaryValue: { title: { source: cell } } },
    }),
  },
  {
    name: "axes.secondaryCategory.title.source",
    chart: (_range, cell) => ({
      axes: { secondaryCategory: { title: { source: cell } } },
    }),
  },
  {
    name: "axes.secondaryValue.title.source",
    chart: (_range, cell) => ({
      axes: { secondaryValue: { title: { source: cell } } },
    }),
  },
];

it.each(chartOverflowReferenceSlots.flatMap(slot => [
  {...slot, shift: "down", axis: "row" as const, edge: {row: 4, col: 1}},
  {...slot, shift: "right", axis: "column" as const, edge: {row: 1, col: 4}},
]))("rejects $shift overflow referenced by externally hosted chart $name", async ({axis, edge, chart: createChart}) => {
  const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "sheet.create", name: "Sheet3"});
    const rangeReference = {sheetId, range: {start: edge, end: edge}}, cellReference = {sheetId, cell: edge};
    const safeRange = {sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}};
    await commit(runtime, {kind: "chart.create", definition: {sheetId: "sheet-3", name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "bubble", ...createChart(rangeReference, cellReference, safeRange)}}});
    const before = runtime.snapshot(), listener = vi.fn();
    runtime.subscribe(listener);
    const command: WorkbookCommand = {kind: "range.shiftCells", sheetId, axis, operation: "insert",
      range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}};
    expect(await canApply(runtime, command)).toBe(false);
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute(command)).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect(runtime.snapshot().revision).toBe(before.revision);
    expect(listener).not.toHaveBeenCalled();
  } finally {runtime.dispose();}
});
