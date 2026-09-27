import { expect, it, vi } from "vitest";
vi.mock("@msheet/workbook", () => { throw Error("Use current workbook"); });
vi.mock("../SpreadsheetSession", () => { throw Error("Use current session"); });
import type { ChartDefinition, WorkbookCommand } from "@msheet/workbook-runtime";
import { createWorkbookSession, createWorkbookChartEditor, getWorkbookChartInsertionReadModel } from "../runtime";
const sheetId = "sheet-1";
const bank = "Bank\tBalance\tCost\tUnique\nBP\t200000\t167000\t200\nAWB\t300000\t267000\t400\nDeel\t262500\t229500\t556";
const months = "Month\tRevenue\tCost\tPlan\nJan\t10\t4\t12\nFeb\t15\t6\t18";
const reference = (col: number, startRow = 1, endRow = 3, endCol = col) => ({sheetId, range: {start: {row: startRow, col}, end: {row: endRow, col: endCol}}});
const points = [[200000, 167000, 200], [300000, 267000, 400], [262500, 229500, 556]];
async function fixture(data = bank, selection = "A1:D4", series?: NonNullable<ChartDefinition["chart"]>["series"]) {
  const session = createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
  try {
    await session.pasteText(data); session.goTo(selection);
    const model = getWorkbookChartInsertionReadModel(session.snapshot());
    if (!model.enabled) throw Error("Expected insertion");
    expect(await session.execute({kind: "session.insertChart", expectedRevision: model.expectedRevision,
      definition: {...model.definition, ...(series ? {chart: {...model.definition.chart, series}} : {}),
        anchor: {cell: model.preferredCell, offsetX: 12, offsetY: 12, width: 420, height: 260}}})).toMatchObject({status: "committed"});
    const id = session.snapshot().selectedSheetObjectId;
    if (!id) throw Error("Expected chart");
    const editor = createWorkbookChartEditor(session, id);
    const history = [session.snapshot().workbook.document()];
    const record = () => history.push(session.snapshot().workbook.document());
    const edit = async (command: () => Promise<boolean>) => {editor.read(); expect(await command()).toBe(true); record();};
    const commit = async (command: WorkbookCommand) => {expect(await session.execute(command)).toMatchObject({status: "committed"}); record();};
    return {session, editor, id, edit, commit,
      type: (type: "bubble" | "column") => edit(() => editor.commands.setType(id, type)),
      definition: () => session.snapshot().workbook.object(id)?.chart,
      data: () => session.snapshot().workbook.chartData(id),
      points: () => session.snapshot().workbook.chartData(id)?.series[0]?.points.map(p => [p.x?.numericValue, p.y.numericValue, p.bubbleSize?.numericValue]),
      visibility: (axis: "row" | "column", indexes: number[], hidden: boolean) => commit({kind: "sheet.setAxisVisibility", sheetId, axis, writes: indexes.map(index => ({index, hidden}))}),
      async history() {
        for (let i = history.length - 2; i >= 0; i--) {await session.undo(); expect(session.snapshot().workbook.document()).toEqual(history[i]);}
        for (let i = 1; i < history.length; i++) {await session.redo(); expect(session.snapshot().workbook.document()).toEqual(history[i]);}
      },
      dispose() {editor.dispose(); session.dispose();},
    };
  } catch (error) {session.dispose(); throw error;}
}
const fullRanges = {bubbleSizeRangeText: "D2:D4", valuesRangeText: "C2:C4", xValuesRangeText: "B2:B4"};

it("infers the original column roles and restores all series on conversion back", async () => {
  const f = await fixture(months, "A1:D3");
  try {
    await f.edit(() => f.editor.commands.setSourceOrientation(f.id, "columns"));
    await f.type("bubble");
    expect(f.definition()?.series).toBeUndefined();
    expect(f.data()?.categories.map(c => c.text)).toEqual(["Jan", "Feb"]);
    expect(f.points()).toEqual([[10, 4, 12], [15, 6, 18]]);
    expect(f.editor.read()).toMatchObject({series: [{name: "Cost", bubbleSizeRangeText: "D2:D3", valuesRangeText: "C2:C3", xValuesRangeText: "B2:B3"}], seriesCount: 1});
    await f.type("column");
    expect(f.editor.read()?.series.map(s => s.name)).toEqual(["Revenue", "Cost", "Plan"]);
    await f.history();
  } finally {f.dispose();}
});
it("materializes the original transposed Bubble roles and source name cell", async () => {
  const f = await fixture("\tJan\tFeb\tMar\nRevenue\t10\t15\t20\nCost\t4\t6\t8\nPlan\t12\t18\t24");
  try {
    await f.edit(() => f.editor.commands.setSourceOrientation(f.id, "rows")); await f.type("bubble");
    expect(f.data()?.categories.map(c => c.text)).toEqual(["Jan", "Feb", "Mar"]);
    expect(f.points()).toEqual([[10, 4, 12], [15, 6, 18], [20, 8, 24]]);
    expect(f.editor.read()).toMatchObject({series: [{name: "Cost", nameRangeText: "A3", bubbleSizeRangeText: "B4:D4", valuesRangeText: "B3:D3", xValuesRangeText: "B2:D2"}], seriesCount: 1});
    await f.edit(() => f.editor.commands.setSeriesRange(f.id, 0, "values", reference(1, 2, 2, 3)));
    expect(f.definition()?.series).toMatchObject([{bubbleSizeSource: reference(1, 3, 3, 3), valuesSource: reference(1, 2, 2, 3), xValuesSource: reference(1, 1, 1, 3), nameSource: {cell: {row: 2, col: 0}, sheetId}}]);
    await f.history();
  } finally {f.dispose();}
});
it("retains presentation-only color through the original Bubble round trip", async () => {
  const f = await fixture(months, "A1:D3");
  try {
    await f.edit(() => f.editor.commands.setSourceOrientation(f.id, "columns"));
    await f.edit(() => f.editor.commands.setSeriesColor(f.id, 1, "#123456")); expect(f.definition()?.series).toHaveLength(3);
    await f.type("bubble"); expect(f.data()?.series[0]).toMatchObject({name: "Cost", color: "#123456"});
    expect(f.points()).toEqual([[10, 4, 12], [15, 6, 18]]);
    await f.type("column"); expect(f.data()?.series).toMatchObject([{name: "Revenue"}, {name: "Cost", color: "#123456"}, {name: "Plan"}]);
    await f.history();
  } finally {f.dispose();}
});
it("applies inferred Bubble presentation edits only to the original Y source slot", async () => {
  const f = await fixture(months, "A1:D3");
  try {
    await f.edit(() => f.editor.commands.setSourceOrientation(f.id, "columns"));
    await f.edit(() => f.editor.commands.setSeriesColor(f.id, 0, "#654321")); await f.type("bubble");
    expect(f.editor.read()?.series[0]?.color).toBe("#34a853");
    const before = f.definition()?.series;
    await f.edit(() => f.editor.commands.setSeriesName(f.id, 0, {kind: "text", text: "Operating cost"}));
    await f.edit(() => f.editor.commands.setSeriesColor(f.id, 0, "#abcdef"));
    await f.edit(() => f.editor.commands.setSeriesStyle(f.id, 0, {line: {width: 3}}));
    expect(f.definition()?.series).toEqual([before?.[0], {...before?.[1], color: "#abcdef", name: "Operating cost", style: {line: {width: 3}}}, {...before?.[2], color: "#fbbc04"}]);
    expect(f.data()?.series[0]).toMatchObject({name: "Operating cost", color: "#abcdef"}); expect(f.points()).toEqual([[10, 4, 12], [15, 6, 18]]);
    await f.type("column");
    expect(f.data()?.series.map(s => ({name: s.name, values: s.points.map(p => p.y.numericValue)}))).toEqual([{name: "Revenue", values: [10, 15]}, {name: "Operating cost", values: [4, 6]}, {name: "Plan", values: [12, 18]}]);
    expect(f.data()?.series[1]?.color).toBe("#abcdef"); await f.history();
  } finally {f.dispose();}
});
it("keeps inferred Bubble editable with every original data row hidden", async () => {
  const f = await fixture();
  try {
    await f.type("bubble"); await f.edit(() => f.editor.commands.updateDataOptions(f.id, {includeHiddenRows: false}));
    await f.edit(() => f.editor.commands.setSeriesColor(f.id, 0, "#ea4335"));
    const before = f.definition()?.series;
    await f.visibility("row", [1, 2, 3], true);
    expect(f.editor.read()).toMatchObject({series: [{...fullRanges, name: "Cost"}], seriesCount: 1});
    await f.edit(() => f.editor.commands.setSeriesColor(f.id, 0, "#abcdef"));
    expect(f.definition()?.series).toEqual([before?.[0], {...before?.[1], color: "#abcdef"}, before?.[2]]);
    await f.visibility("row", [1, 2, 3], false);
    expect(f.data()?.series[0]).toMatchObject({name: "Cost", color: "#abcdef"}); expect(f.points()).toEqual(points); await f.history();
  } finally {f.dispose();}
});
it.each(["inferred", "indexed"] as const)("keeps %s Bubble editable with its original Y column hidden", async mode => {
  const f = await fixture(bank, "A1:D4", mode === "indexed" ? [{sourceIndex: 1, xValuesSource: reference(1), bubbleSizeSource: reference(3)}] : undefined);
  try {
    await f.type("bubble"); await f.edit(() => f.editor.commands.setSeriesRange(f.id, 0, "xValues", reference(1)));
    await f.edit(() => f.editor.commands.updateDataOptions(f.id, {includeHiddenColumns: false})); await f.visibility("column", [2], true);
    if (mode === "indexed") expect(f.data()).toBeNull();
    else expect(f.data()?.series).toEqual([]);
    expect(f.editor.read()).toMatchObject({series: [fullRanges], seriesCount: 1});
    if (mode === "indexed") expect(f.definition()?.series?.[0]?.sourceIndex).toBe(1);
    else expect(f.definition()?.series?.[0]?.valuesSource).toEqual(reference(2));
    await f.edit(() => f.editor.commands.setSeriesColor(f.id, 0, "#abcdef"));
    await f.visibility("column", [2], false); expect(f.points()).toEqual(points);
    expect(f.data()?.series[0]?.color).toBe("#abcdef"); await f.history();
  } finally {f.dispose();}
});
it("adds the explicit Bubble size range with every original data row hidden", async () => {
  const f = await fixture(bank, "A1:D4", [{sourceIndex: 1, xValuesSource: reference(1)}]);
  try {
    await f.type("bubble"); await f.edit(() => f.editor.commands.updateDataOptions(f.id, {includeHiddenRows: false})); await f.visibility("row", [1, 2, 3], true);
    expect(f.editor.read()).toMatchObject({series: [{...fullRanges, bubbleSizeRangeText: "", sourceIndex: 1}], seriesCount: 1});
    await f.edit(() => f.editor.commands.setSeriesRange(f.id, 0, "bubbleSizes", reference(3)));
    expect(f.definition()?.series).toMatchObject([{sourceIndex: 1, xValuesSource: reference(1), bubbleSizeSource: reference(3)}]);
    expect(f.editor.read()?.series[0]).toMatchObject({bubbleSizeRangeText: "D2:D4", valuesRangeText: "C2:C4"}); await f.history();
  } finally {f.dispose();}
});
it("retains the inferred Cost name when materializing its original Y range", async () => {
  const f = await fixture();
  try {
    await f.type("bubble"); await f.edit(() => f.editor.commands.setSeriesRange(f.id, 0, "values", reference(2)));
    expect(f.definition()?.series).toMatchObject([{bubbleSizeSource: reference(3), valuesSource: reference(2), xValuesSource: reference(1), nameSource: {cell: {row: 0, col: 2}, sheetId}}]);
    expect(f.data()?.series[0]?.name).toBe("Cost"); await f.history();
  } finally {f.dispose();}
});
it("materializes full inferred ranges while the original edge row is hidden", async () => {
  const f = await fixture();
  try {
    await f.type("bubble"); await f.edit(() => f.editor.commands.updateDataOptions(f.id, {includeHiddenRows: false})); await f.visibility("row", [3], true);
    expect(f.editor.read()?.series[0]).toMatchObject(fullRanges);
    await f.edit(() => f.editor.commands.setSeriesRange(f.id, 0, "xValues", reference(1)));
    expect(f.definition()?.series).toMatchObject([{bubbleSizeSource: reference(3), valuesSource: reference(2), xValuesSource: reference(1)}]);
    expect(f.points()).toEqual(points.slice(0, 2)); await f.visibility("row", [3], false); expect(f.points()).toEqual(points); await f.history();
  } finally {f.dispose();}
});
it("aligns original Y and size values with an offset X range across either hidden row", async () => {
  const f = await fixture();
  try {
    await f.type("bubble"); await f.commit({kind: "cells.write", sheetId, writes: [10, 20, 30].map((n, i) => ({row: i + 5, col: 4, input: String(n)}))});
    await f.edit(() => f.editor.commands.updateDataOptions(f.id, {includeHiddenRows: false}));
    await f.edit(() => f.editor.commands.setSeriesRange(f.id, 0, "xValues", reference(4, 5, 7)));
    await f.visibility("row", [2], true);
    const verify = () => {expect(f.data()?.categories.map(c => c.text)).toEqual(["BP", "Deel"]); expect(f.points()).toEqual([[10, 167000, 200], [30, 229500, 556]]);};
    verify(); await f.visibility("row", [2], false); await f.visibility("row", [6], true); verify(); await f.history();
  } finally {f.dispose();}
});
it("materializes full inferred roles across the original filtered middle-row gap", async () => {
  const f = await fixture();
  try {
    await f.type("bubble");
    await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 3}}, criteria: {0: {type: "oneOf", values: ["BP", "Deel"]}}});
    await f.edit(() => f.editor.commands.updateDataOptions(f.id, {includeFilteredRows: false}));
    expect(f.editor.read()?.series[0]).toMatchObject(fullRanges);
    await f.edit(() => f.editor.commands.setSeriesRange(f.id, 0, "values", reference(2)));
    expect(f.definition()?.series).toMatchObject([{bubbleSizeSource: reference(3), valuesSource: reference(2), xValuesSource: reference(1)}]);
    expect(f.points()).toEqual([points[0], points[2]]);
    await f.commit({kind: "filter.remove", target: {kind: "range", sheetId}});
    expect(f.points()).toEqual(points); await f.history();
  } finally {f.dispose();}
});
