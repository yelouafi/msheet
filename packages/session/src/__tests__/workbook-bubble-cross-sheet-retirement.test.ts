import { expect, it, vi } from "vitest";
vi.mock("@msheet/workbook", () => { throw Error("Use current workbook"); });
vi.mock("../SpreadsheetSession", () => { throw Error("Use current session"); });
import type { ChartDefinition } from "@msheet/workbook-runtime";
import { createWorkbookSession, createWorkbookChartEditor } from "../runtime";
const chartSheet = "sheet-1", roleSheet = "sheet-2", objectId = "object-1";
const range = (sheetId: string, col: number, end = 1) => ({sheetId, range: {start: {row: 0, col}, end: {row: end, col}}});
const roles = (sheetId: string, end = 1) => ({xValuesSource: range(sheetId, 0, end), valuesSource: range(sheetId, 1, end), bubbleSizeSource: range(sheetId, 2, end)});
const globalSource = (endCol = 3) => ({kind: "range" as const, sheetId: chartSheet, orientation: "columns" as const, range: {start: {row: 0, col: 0}, end: {row: 2, col: endCol}}});
async function fixture(chart: ChartDefinition["chart"], sheets: readonly string[]) {
  const session = createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
  try {
    for (const [index, data] of sheets.entries()) {
      if (index) expect(await session.execute({kind: "sheet.create", name: `Roles ${index}`})).toMatchObject({status: "committed"});
      if (data) expect(await session.execute({kind: "cells.write", sheetId: `sheet-${index + 1}`, writes: data.split("\n").flatMap((line, row) => line.split("\t").map((input, col) => ({row, col, input})))})).toMatchObject({status: "committed"});
    }
    expect(await session.execute({kind: "chart.create", definition: {sheetId: chartSheet, name: "Chart", zIndex: 0, anchor: {cell: {row: 0, col: 5}, offsetX: 12, offsetY: 12, width: 420, height: 260}, chart}})).toMatchObject({status: "committed"});
    const editor = createWorkbookChartEditor(session, objectId);
    const history = [session.snapshot().workbook.document()];
    return {session, editor,
      definition: () => session.snapshot().workbook.object(objectId)?.chart,
      data: () => session.snapshot().workbook.chartData(objectId),
      async edit(command: () => Promise<boolean>) {editor.read(); expect(await command()).toBe(true); history.push(session.snapshot().workbook.document());},
      async hide(sheetId: string, axis: "row" | "column") {
        expect(await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis, writes: [{index: 0, hidden: true}, {index: 1, hidden: true}]})).toMatchObject({status: "committed"});
        history.push(session.snapshot().workbook.document());
      },
      async verifyHistory() {
        for (let i = history.length - 2; i >= 0; i--) {await session.undo(); expect(session.snapshot().workbook.document()).toEqual(history[i]);}
        for (let i = 1; i < history.length; i++) {await session.redo(); expect(session.snapshot().workbook.document()).toEqual(history[i]);}
      },
      dispose() {editor.dispose(); session.dispose();},
    };
  } catch (error) {session.dispose(); throw error;}
}
const sourceData = "Label\tX\tMetadata Y\tSize\nA\t1\t10\t100\nB\t2\t20\t200";
const roleData = "1\t10\t100\n2\t20\t200\n3\t30\t300";

it("preserves the exact cross-sheet source name when explicit Y is cleared", async () => {
  const explicit = roles(roleSheet);
  const f = await fixture({type: "bubble", source: globalSource(), series: [{...explicit, sourceIndex: 1}]}, [sourceData, "3\t30\t300\n4\t40\t400"]);
  try {
    expect(f.editor.read()?.series[0]).toMatchObject({name: "Metadata Y", nameRangeText: "C1", nameSheetId: chartSheet, valuesRangeText: "B1:B2", valuesSheetId: roleSheet, valuesSourceOverridden: true});
    expect(f.data()?.series[0]?.points.map(p => p.y.numericValue)).toEqual([30, 40]);
    await f.edit(() => f.editor.commands.setSeriesRange(objectId, 0, "values", undefined));
    expect(f.definition()?.series?.[0]).toMatchObject({bubbleSizeSource: explicit.bubbleSizeSource, xValuesSource: explicit.xValuesSource, nameSource: {cell: {row: 0, col: 2}, sheetId: chartSheet}});
    expect(f.definition()?.series?.[0]?.sourceIndex).toBeUndefined();
    expect(f.definition()?.series?.[0]?.valuesSource).toBeUndefined();
    expect(f.editor.read()?.series[0]).toMatchObject({name: "Metadata Y", nameRangeText: "C1", nameSheetId: chartSheet, valuesRangeText: ""});
    await f.verifyHistory();
    expect(f.editor.read()?.series[0]?.name).toBe("Metadata Y");
  } finally {f.dispose();}
});

it("keeps spec-indexed Bubble styles when metadata indexes are duplicated", async () => {
  const firstStyle = {fill: {color: "#111111"}, line: {color: "#222222", width: 2}, marker: {shape: "square" as const, size: 6}};
  const secondStyle = {fill: {color: "#333333"}, line: {color: "#444444", width: 4}, marker: {shape: "diamond" as const, size: 10}};
  const f = await fixture({type: "bubble", source: globalSource(), dataOptions: {includeHiddenRows: false}, series: [{...roles(roleSheet), sourceIndex: 1}, {...roles("sheet-3"), sourceIndex: 1}], seriesStyles: [firstStyle, secondStyle]}, [sourceData.replace("Metadata Y", "Y"), "1\t10\t100\n2\t20\t200", "1\t10\t100\n2\t20\t200"]);
  try {
    await f.hide(roleSheet, "row");
    expect(f.data()?.series).toMatchObject([{presentationIndex: 1, sourceIndex: 1}]);
    expect(f.editor.read()?.series.map(series => series.style)).toEqual([firstStyle, secondStyle]);
    await f.edit(() => f.editor.commands.setSeriesRange(objectId, 1, "xValues", roles("sheet-3").xValuesSource));
    expect(f.definition()?.seriesStyles).toBeUndefined();
    expect(f.definition()?.series?.map(series => series.style)).toEqual([firstStyle, secondStyle]);
    await f.verifyHistory();
  } finally {f.dispose();}
});

it("keeps source-less cross-sheet Bubble editable while roles are cleared and restored", async () => {
  const explicit = roles(roleSheet, 2);
  const f = await fixture({type: "bubble", series: [{...explicit, name: "Cross-sheet"}]}, ["", roleData]);
  try {
    const expected = {bubbleSizeRangeText: "C1:C3", name: "Cross-sheet", valuesRangeText: "B1:B3", xValuesRangeText: "A1:A3"};
    for (const [role, field, source] of [
      ["bubbleSizes", "bubbleSizeRangeText", explicit.bubbleSizeSource],
      ["xValues", "xValuesRangeText", explicit.xValuesSource],
      ["values", "valuesRangeText", explicit.valuesSource],
    ] as const) {
      await f.edit(() => f.editor.commands.setSeriesRange(objectId, 0, role, undefined));
      expect(f.editor.read()).toMatchObject({series: [{...expected, [field]: ""}], seriesCount: 1});
      if (role === "values") {
        const cleared = f.session.snapshot().workbook.document();
        await f.session.undo(); expect(f.editor.read()?.series[0]?.valuesRangeText).toBe("B1:B3");
        await f.session.redo(); expect(f.session.snapshot().workbook.document()).toEqual(cleared);
        expect(f.editor.read()?.series[0]?.valuesRangeText).toBe("");
      }
      await f.edit(() => f.editor.commands.setSeriesRange(objectId, 0, role, source));
    }
    expect(f.data()?.series[0]?.points.map(p => [p.x?.numericValue, p.y.numericValue, p.bubbleSize?.numericValue])).toEqual([[1, 10, 100], [2, 20, 200], [3, 30, 300]]);
    await f.verifyHistory();
  } finally {f.dispose();}
});

it("edits complete explicit Bubble roles while the global source is hidden", async () => {
  const f = await fixture({type: "bubble", source: globalSource(1), dataOptions: {includeHiddenColumns: false}, series: [{...roles(roleSheet, 2), name: "Explicit"}]}, ["Label\tLegacy\nA\t7\nB\t8", roleData]);
  try {
    await f.hide(chartSheet, "column");
    expect(f.editor.read()).toMatchObject({series: [{bubbleSizeRangeText: "C1:C3", bubbleSizeSheetId: roleSheet, name: "Explicit", valuesRangeText: "B1:B3", valuesSheetId: roleSheet, xValuesRangeText: "A1:A3", xValuesSheetId: roleSheet}], seriesCount: 1});
    await f.edit(() => f.editor.commands.setSeriesColor(objectId, 0, "#123456"));
    expect(f.data()?.series[0]?.color).toBe("#123456");
    expect(f.data()?.series[0]?.points.map(p => [p.x?.numericValue, p.y.numericValue, p.bubbleSize?.numericValue])).toEqual([[1, 10, 100], [2, 20, 200], [3, 30, 300]]);
    await f.verifyHistory();
  } finally {f.dispose();}
});
