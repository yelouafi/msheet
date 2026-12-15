import {expect, it} from "vitest";
import {createWorkbookRuntime, type ChartDefinition} from "../index";
const sheetId = "sheet-1";
const definition = (chart: ChartDefinition["chart"]): ChartDefinition => ({sheetId, name: "Chart", zIndex: 0,
  anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart});
it("retains every inferred series beyond Pie and visibility projection without publication", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [["Month", "Sales", "Costs"], ["Jan", "10", "5"], ["Feb", "20", "8"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await runtime.execute({kind: "chart.create", definition: definition({type: "pie", source: {kind: "range", sheetId, orientation: "columns",
    range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}}, dataOptions: {includeHiddenColumns: false}, seriesStyles: [{color: "#123456"}]})});
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 2, hidden: true}]});
  const snapshot = runtime.snapshot(), before = snapshot.document(), definitions = snapshot.chartSeriesDefinitions("object-1")!;
  expect(definitions).toMatchObject({kind: "ordinary", inferred: true, implicitBubblePresentationIndex: null,
    series: [{sourceIndex: 0, style: {color: "#123456"}}, {sourceIndex: 1}]});
  expect(snapshot.chartData("object-1")?.series).toHaveLength(1);
  expect(Object.isFrozen(definitions.series)).toBe(true);
  expect(runtime.snapshot()).toBe(snapshot); expect(snapshot.document()).toEqual(before);
  await runtime.execute({kind: "chart.update", objectId: "object-1", definition: definition({series: [{valuesSource: {sheetId,
    areas: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}, {start: {row: 2, col: 2}, end: {row: 2, col: 2}}]}}]})});
  expect(runtime.snapshot().chartSeriesDefinitions("object-1")?.inferred).toBe(false);
  expect(runtime.snapshot().chartSeriesDefinitions("object-1")?.series[0].valuesSource).toHaveProperty("areas");
  expect(snapshot.chartSeriesDefinitions("object-1")).toEqual(definitions);
  expect(snapshot.chartSeriesDefinitions("missing")).toBeNull();
  expect(() => snapshot.chartSeriesDefinitions(null as unknown as string)).toThrow("chart identity");
});
it("identifies the implicit Bubble Y presentation without materializing or losing its X/size roles", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [["1", "10", "100"], ["2", "20", "200"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await runtime.execute({kind: "chart.create", definition: definition({type: "bubble", source: {kind: "range", sheetId, orientation: "columns",
    range: {start: {row: 0, col: 0}, end: {row: 1, col: 2}}}})});
  expect(runtime.snapshot().chartSeriesDefinitions("object-1")).toMatchObject({kind: "ordinary", inferred: true,
    series: [{sourceIndex: 0}, {sourceIndex: 1}, {sourceIndex: 2}], implicitBubblePresentationIndex: 1});
});
it("does not collapse cross-sheet named vectors into a one-sheet editable reference", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "cells.write", sheetId, writes: [["Month", "Sales"], ["Jan", "10"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "Feb"}, {row: 0, col: 1, input: "20"}]});
  const name = runtime.snapshot().sheets[0].name;
  await runtime.execute({kind: "name.setFormula", name: "SplitData", sheetId, baseCell: {row: 0, col: 0},
    refersTo: `=('${name}'!$A$1:$B$2,'Other'!$A$1:$B$1)`});
  await runtime.execute({kind: "chart.create", definition: definition({source: {kind: "namedRange", name: "SplitData", orientation: "columns"}})});
  const metadata = runtime.snapshot().chartSeriesDefinitions("object-1")!;
  expect(metadata.seriesNames).toEqual(["Sales"]);
  expect(metadata.sourceSeries?.[0].valuesSource).toBeUndefined(); expect(metadata.sourceCategorySource).toBeUndefined();
  expect(runtime.snapshot().chartData("object-1")!.series[0].points.map(point => point.y.cell?.sheetId)).toEqual([sheetId, "sheet-2"]);
});
it("applies read limits to inferred series without affecting publication", async () => {
  const runtime = createWorkbookRuntime({rows: 1000, cols: 10, calculationLimits: {maxCellReads: 50}}, () => {});
  expect((await runtime.execute({kind: "chart.create", definition: definition({source: {kind: "range", sheetId, orientation: "columns",
    range: {start: {row: 0, col: 0}, end: {row: 999, col: 1}}}})})).status).toBe("committed");
  const snapshot = runtime.snapshot();
  expect(() => snapshot.chartSeriesDefinitions("object-1")).toThrow();
  expect(runtime.snapshot()).toBe(snapshot);
});
it.each(["columns", "rows"] as const)("retains exact ordinary source metadata and dormant names in %s orientation", async (orientation) => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const matrix = [["Month", "Sales", "Costs"], ["Jan", "10", "5"], ["Feb", "", "8"], ["Mar", "30", "9"]];
  const cells = orientation === "columns" ? matrix : matrix[0].map((_, col) => matrix.map(row => row[col]));
  await runtime.execute({kind: "cells.write", sheetId, writes: cells.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
  const areas = orientation === "columns" ? [range(0, 0, 1, 2), range(3, 0, 3, 2)] : [range(0, 0, 2, 1), range(0, 3, 2, 3)];
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 8, col: 8, input: "Dormant label"}]});
  const vector = (index: number) => ({sheetId, areas: orientation === "columns" ? [range(1, index), range(3, index)] : [range(index, 1), range(index, 3)]});
  const sourceLine = (index: number) => ({sheetId, range: orientation === "columns" ? range(1, index, 3, index) : range(index, 1, index, 3)});
  expect((await runtime.execute({kind: "chart.create", definition: definition({type: "pie", source: {kind: "range", sheetId, orientation, areas},
    series: [{sourceLine: sourceLine(2)}, {sourceLine: sourceLine(1), nameSource: {sheetId, cell: {row: 8, col: 8}}}]})})).status).toBe("committed");
  const snapshot = runtime.snapshot(), metadata = snapshot.chartSeriesDefinitions("object-1")!;
  expect(metadata.seriesNames).toEqual(["Costs", "Dormant label"]);
  expect(metadata.sourceSeries?.map(series => series.valuesSource)).toEqual([vector(1), vector(2)]);
  expect(metadata.sourceSeries?.map(series => series.sourceLines)).toEqual([[sourceLine(1)], [sourceLine(2)]]);
  expect(metadata.series.map(series => series.sourceLine)).toEqual([sourceLine(2), sourceLine(1)]);
  expect(metadata.sourceCategorySource).toEqual(vector(0));
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 8, col: 8, input: "Updated label"}]});
  expect(runtime.snapshot().chartSeriesDefinitions("object-1")?.seriesNames).toEqual(["Costs", "Updated label"]);
  expect(metadata.seriesNames).toEqual(["Costs", "Dormant label"]);
});
it.each(["columns", "rows"] as const)("captures split Bubble role references in %s orientation", async (orientation) => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const matrix = [["Name", "X", "Y", "Size"], ["Jan", "1", "10", "100"], ["Feb", "2", "", "200"], ["Mar", "3", "30", "300"]];
  const cells = orientation === "columns" ? matrix : matrix[0].map((_, col) => matrix.map(row => row[col]));
  await runtime.execute({kind: "cells.write", sheetId, writes: cells.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
  const areas = orientation === "columns" ? [range(0, 0, 1, 3), range(3, 0, 3, 3)] : [range(0, 0, 3, 1), range(0, 3, 3, 3)];
  await runtime.execute({kind: "chart.create", definition: definition({type: "bubble", source: {kind: "range", sheetId, orientation, areas}})});
  const roles = runtime.snapshot().chartSeriesDefinitions("object-1")!.implicitBubbleRoles!;
  const role = (index: number) => ({sheetId, areas: orientation === "columns" ? [range(1, index), range(3, index)] : [range(index, 1), range(index, 3)]});
  expect(roles).toMatchObject({xValuesSource: role(1), valuesSource: role(2), bubbleSizeSource: role(3),
    nameSource: {sheetId, cell: orientation === "columns" ? {row: 0, col: 2} : {row: 2, col: 0}}});
});
