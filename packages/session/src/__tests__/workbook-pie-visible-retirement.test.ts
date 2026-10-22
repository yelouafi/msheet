import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
const sheetId = "sheet-1", objectId = "object-1";
it.each(["authored", "implicit"] as const)("converts the original first visible %s series to Pie and restores exact history", async mode => {
  const s = createWorkbookSession({rows: 8, cols: 8}, error => {throw error;});
  const names = () => s.snapshot().workbook.chartData(objectId)?.series.map(series => series.name);
  const setType = (chartType: "pie" | "scatter") => s.execute({kind: "session.setChartType", sheetId, objectId, expectedRevision: s.snapshot().workbook.revision, chartType});
  const visibility = (hidden: boolean) => s.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden}]});
  try {
    await s.pasteText("Category\tHidden\tVisible\nA\t10\t100\nB\t20\t200");
    const series = [{name: "Hidden", sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}, style: {fill: {color: "#aa0000"}}}, {name: "Visible", sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}, style: {fill: {color: "#0000aa"}}}];
    expect(await s.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 12, offsetY: 12, width: 420, height: 260},
      chart: {type: "line", dataOptions: {includeHiddenColumns: false}, ...(mode === "authored" ? {series} : {}),
        source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}}}}})).toMatchObject({status: "committed"});
    const shownLine = s.snapshot().workbook.document();
    expect(await visibility(true)).toMatchObject({status: "committed"});
    expect(names()).toEqual(["Visible"]);
    const before = s.snapshot().workbook.document();
    expect(await setType("pie")).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.object(objectId)?.chart).toMatchObject({type: "pie", series: mode === "authored" ? [series[1], series[0]] : [{sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}}, {sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}}]});
    expect(names()).toEqual(["Visible"]);
    const pie = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    expect(s.snapshot().workbook.object(objectId)?.chart?.type).toBe("line");
    if (mode === "implicit") expect(s.snapshot().workbook.object(objectId)?.chart?.series).toBeUndefined();
    else expect(s.snapshot().workbook.object(objectId)?.chart?.series).toEqual(series);
    // Visibility is now a session command with its own history entry.
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(shownLine); expect(names()).toEqual(["Hidden", "Visible"]);
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(pie);
    expect(await visibility(false)).toMatchObject({status: "committed"}); expect(names()).toEqual(["Visible"]);
    const shownPie = s.snapshot().workbook.document();
    expect(await setType("scatter")).toMatchObject({status: "committed"}); expect(names()).toEqual(["Visible", "Hidden"]);
    const scatter = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(shownPie); expect(names()).toEqual(["Visible"]);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(scatter); expect(names()).toEqual(["Visible", "Hidden"]);
  } finally {s.dispose();}
});
