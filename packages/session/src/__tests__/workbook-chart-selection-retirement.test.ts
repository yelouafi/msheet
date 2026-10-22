import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookChartEditor, getWorkbookChartInsertionReadModel} from "../runtime";
it("preserves the original range chart selection, live data, presentation and source editing flow", async () => {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  const sheetId = "sheet-1";
  try {
    await s.pasteText("Month\tRevenue\tCost\nJan\t10\t4\nFeb\t15\t6"); s.goTo("A1:C3");
    const insertion = getWorkbookChartInsertionReadModel(s.snapshot());
    if (!insertion.enabled) throw Error("Expected insertion");
    const history = [s.snapshot().workbook.document()];
    expect(await s.execute({kind: "session.insertChart", expectedRevision: insertion.expectedRevision, definition: {...insertion.definition,
      anchor: {cell: insertion.preferredCell, offsetX: 12, offsetY: 12, width: 420, height: 260}}})).toMatchObject({status: "committed"});
    history.push(s.snapshot().workbook.document());
    const id = s.snapshot().selectedSheetObjectId;
    if (!id) throw Error("Expected selected chart");
    const editor = createWorkbookChartEditor(s, id);
    const data = () => s.snapshot().workbook.chartData(id);
    const edit = async (command: () => Promise<boolean>) => {editor.read(); expect(await command()).toBe(true); history.push(s.snapshot().workbook.document());};
    try {
      expect(s.snapshot().workbook.object(id)).toMatchObject({kind: "chart", sheetId, chart: {type: "column", source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}}}});
      expect(data()?.categories.map(c => c.text)).toEqual(["Jan", "Feb"]);
      expect(data()?.series.map(series => ({name: series.name, values: series.points.map(p => p.y.numericValue)}))).toEqual([{name: "Revenue", values: [10, 15]}, {name: "Cost", values: [4, 6]}]);
      expect(editor.read()).toMatchObject({activeSheetId: sheetId, objectId: id, categoryCount: 2, chartType: "column",
        chartTypes: ["column", "bar", "line", "area", "pie", "doughnut", "scatter", "bubble"], customColors: [],
        series: [{color: "#4285f4", index: 0, name: "Revenue"}, {color: "#34a853", index: 1, name: "Cost"}], seriesCount: 2,
        showLegend: true, sourceOrientation: "columns", sourceRangeText: "A1:C3", sourceSheetId: sheetId, title: "Chart 1"});
      expect(s.snapshot().workbook.chartSeriesDefinitions(id)).toMatchObject({
        sourceCategorySource: {sheetId, range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}},
        sourceSeries: [1, 2].map(col => ({valuesSource: {sheetId, range: {start: {row: 1, col}, end: {row: 2, col}}}, nameSource: {sheetId, cell: {row: 0, col}}})),
      });
      expect(await s.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "24"}]})).toMatchObject({status: "committed"}); history.push(s.snapshot().workbook.document());
      expect(data()?.series[0]?.points.map(p => p.y.numericValue)).toEqual([10, 24]);
      await edit(() => editor.commands.setSourceOrientation(id, "rows"));
      expect(editor.read()).toMatchObject({sourceOrientation: "rows", categoryCount: 2, seriesCount: 2});
      expect(data()?.categories.map(c => c.text)).toEqual(["Revenue", "Cost"]);
      expect(data()?.series.map(series => ({name: series.name, values: series.points.map(p => p.y.numericValue)}))).toEqual([{name: "Jan", values: [10, 4]}, {name: "Feb", values: [24, 6]}]);
      await edit(() => editor.commands.setTitle(id, "Sales Mix"));
      await edit(() => editor.commands.setLegendVisible(id, false));
      await edit(() => editor.commands.setType(id, "bar"));
      await edit(() => editor.commands.setSeriesColor(id, 1, "#ABC"));
      const style = {fill: {color: "#FF8800", transparency: 0.35}, line: {color: "#7C3AED", dash: "dashDot" as const, transparency: 0.25, width: 4}, marker: {fill: {color: "#FBBC04", transparency: 0.1}, line: {color: "#111827", width: 2}, shape: "diamond" as const, size: 14}};
      await edit(() => editor.commands.setSeriesStyle(id, 1, style));
      const normalizedStyle = {...style, fill: {...style.fill, color: "#ff8800"}, line: {...style.line, color: "#7c3aed"}, marker: {...style.marker, fill: {...style.marker.fill, color: "#fbbc04"}}};
      expect(editor.read()).toMatchObject({chartType: "bar", title: "Sales Mix", showLegend: false, series: [{color: "#4285f4", index: 0, name: "Jan"}, {color: "#aabbcc", index: 1, name: "Feb", style: normalizedStyle}]});
      expect(s.snapshot().workbook.object(id)?.chart).toMatchObject({type: "bar", title: "Sales Mix", showLegend: false, series: [{sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 1, col: 2}}}}, {sourceLine: {sheetId, range: {start: {row: 2, col: 1}, end: {row: 2, col: 2}}}, color: "#aabbcc", style: normalizedStyle}]});
      expect(s.snapshot().workbook.object(id)?.chart?.seriesStyles).toBeUndefined();
      await edit(() => editor.commands.setSeriesColor(id, 1, undefined));
      await edit(() => editor.commands.setSeriesStyle(id, 1, undefined));
      expect(s.snapshot().workbook.object(id)?.chart?.seriesStyles).toBeUndefined();
      await edit(() => editor.commands.setSourceRange(id, {start: {row: 0, col: 0}, end: {row: 2, col: 1}}));
      expect(editor.read()).toMatchObject({sourceRangeText: "A1:B3", sourceOrientation: "rows"});
      expect(s.snapshot().workbook.object(id)?.chart?.source).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, orientation: "rows"});
      expect(data()?.categories.map(c => c.text)).toEqual(["Revenue"]);
      expect(data()?.series.map(series => ({name: series.name, values: series.points.map(p => p.y.numericValue)}))).toEqual([{name: "Jan", values: [10]}, {name: "Feb", values: [24]}]);
      for (let i = history.length - 2; i >= 0; i--) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(history[i]);}
      for (let i = 1; i < history.length; i++) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(history[i]);}
    } finally {editor.dispose();}
  } finally {s.dispose();}
});
