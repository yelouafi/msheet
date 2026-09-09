import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
const range = (r1: number, c1: number, r2: number, c2: number) => ({sheetId, range: {start: {row: r1, col: c1}, end: {row: r2, col: c2}}});
const definition = (chart: ChartDefinition["chart"]): ChartDefinition => ({sheetId, name: "Bubble", zIndex: 0,
  anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart});
function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status, JSON.stringify(result)).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after.document());
      expect(loaded.runtime.snapshot().chartSeriesDefinitions(objectId)).toEqual(after.chartSeriesDefinitions(objectId));
      expect(loaded.runtime.snapshot().chartData(objectId)).toEqual(after.chartData(objectId));
    } finally {loaded.runtime.dispose();}
  }
  return {runtime, commit};
}

const explicit = (id: string, name: string) => ({name,
  xValuesSource: {...range(0, 0, 2, 0), sheetId: id}, valuesSource: {...range(0, 1, 2, 1), sheetId: id}, bubbleSizeSource: {...range(0, 2, 2, 2), sheetId: id}});
const cells = [[0, 0, "1"], [1, 0, "2"], [2, 0, "3"], [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
  [0, 2, "100"], [1, 2, "200"], [2, 2, "300"]] as const;

it("does not change resolved roles or values when presentation changes", async () => {
  const {runtime, commit} = fixture();
  try {
    for (const [row, col, input] of cells) await commit({kind: "cells.edit", sheetId, row, col, input});
    const series = explicit(sheetId, "Before");
    await commit({kind: "chart.create", definition: definition({type: "bubble", series: [series]})});
    const roles = () => runtime.snapshot().chartData(objectId)!.series.map(series => ({sourceIndex: series.sourceIndex, points: series.points}));
    const before = roles();
    await commit({kind: "chart.update", objectId, definition: definition({type: "bubble", dataLabels: true,
      legend: {overlay: true, position: "bottom"}, showLegend: false, style: {palette: ["#112233", "#445566"]},
      series: [{...series, axisGroup: "secondary", chartType: "scatter", color: "#123456", name: "After", style: {
        fill: {color: "#abcdef", transparency: 1}, line: {color: "#654321", width: 2}, marker: {shape: "diamond", size: 9},
      }}]})});
    expect(roles()).toEqual(before);
  } finally {runtime.dispose();}
});

it("keeps a cross-sheet series independent when another series is hidden or filtered", async () => {
  const {runtime, commit} = fixture(), secondId = "sheet-2";
  try {
    await commit({kind: "sheet.create", name: "Sheet2"});
    for (const id of [sheetId, secondId]) for (const [row, col, input] of cells) await commit({kind: "cells.edit", sheetId: id, row, col, input});
    await commit({kind: "chart.create", definition: definition({type: "bubble", dataOptions: {includeFilteredRows: false, includeHiddenRows: false},
      series: [explicit(sheetId, "Series A"), explicit(secondId, "Series B")]})});
    const before = runtime.snapshot().chartData(objectId)!.series[1];
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
    await commit({kind: "filter.set", target: {kind: "range", sheetId}, range: range(0, 0, 2, 2).range, hasHeaders: true,
      criteria: {0: {type: "oneOf", values: ["3"]}}});
    const data = runtime.snapshot().chartData(objectId)!;
    expect(data.categories.map(category => category.index)).toEqual([0, 1, 2]);
    expect(data.series.find(series => series.name === "Series A")?.points.map(point => point.index)).toEqual([0, 2]);
    expect(data.series.find(series => series.name === "Series B")).toEqual(before);
  } finally {runtime.dispose();}
});
