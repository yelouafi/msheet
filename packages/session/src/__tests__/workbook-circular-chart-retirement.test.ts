import {expect, it, vi} from "vitest";
import {createChartPointRenderViewModel} from "@msheet/charts";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookChartEditor, getWorkbookChartInsertionReadModel} from "../runtime";
const sheetId = "sheet-1", objectId = "object-1";
async function fixture(text: string, selection: string) {
  const session = createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
  try {
    await session.pasteText(text); session.goTo(selection);
    const model = getWorkbookChartInsertionReadModel(session.snapshot());
    if (!model.enabled) throw Error("Expected insertion");
    expect(await session.execute({kind: "session.insertChart", expectedRevision: model.expectedRevision,
      definition: {...model.definition, anchor: {cell: model.preferredCell, offsetX: 12, offsetY: 12, width: 420, height: 260}}})).toMatchObject({status: "committed"});
    return session;
  } catch (error) {session.dispose(); throw error;}
}
it("preserves original slice colors, validation, reset and exact history", async () => {
  const s = await fixture("Month\tRevenue\nJan\t10\nFeb\t15", "A1:B3"), editor = createWorkbookChartEditor(s, objectId);
  try {
    expect(editor.read()?.categoryItems).toEqual([]);
    expect(await editor.commands.setType(objectId, "pie")).toBe(true);
    const defaults = [{color: "#4285f4", index: 0, name: "Jan"}, {color: "#34a853", index: 1, name: "Feb"}];
    expect(editor.read()?.categoryItems).toEqual(defaults);
    const before = s.snapshot().workbook.document();
    expect(await editor.commands.setCategoryColor(objectId, 1, "#ABC")).toBe(true);
    expect(s.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: {sheetId, range: {start: {row: 2, col: 0}, end: {row: 2, col: 1}}}, color: "#aabbcc"}]);
    expect(editor.read()?.categoryItems).toEqual([defaults[0], {...defaults[1], color: "#aabbcc"}]);
    const colored = s.snapshot();
    for (const [categoryIndex, color] of [[5, "#aabbcc"], [0, "not-a-color"]] as const) {
      expect(await s.execute({kind: "session.setChartCategoryColor", sheetId, objectId, expectedRevision: s.snapshot().workbook.revision, categoryIndex, color})).toMatchObject({status: "rejected"});
      expect(s.snapshot().workbook).toBe(colored.workbook); expect(s.snapshot().history).toEqual(colored.history);
    }
    editor.read(); expect(await editor.commands.setCategoryColor(objectId, 1, undefined)).toBe(true);
    expect(s.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toBeUndefined();
    expect(editor.read()?.categoryItems).toEqual(defaults);
    const reset = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(colored.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(reset);
  } finally {editor.dispose(); s.dispose();}
});
it.each(["pie", "doughnut"] as const)("keeps original %s category identities through hidden rows, filtering, rendering and history", async type => {
  const s = await fixture("Category\tSales\nA\t10\nB\t20\nC\t30", "A1:B4"), editor = createWorkbookChartEditor(s, objectId);
  try {
    editor.read(); expect(await editor.commands.setType(objectId, type)).toBe(true); editor.read();
    expect(await editor.commands.updateDataOptions(objectId, {includeFilteredRows: false, includeHiddenRows: false})).toBe(true);
    for (const [index, color] of ["#aa0000", "#00aa00", "#0000aa"].entries()) {
      editor.read(); expect(await editor.commands.setCategoryColor(objectId, index, color)).toBe(true);
    }
    await s.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]});
    const render = () => {
      const chart = s.snapshot().workbook.object(objectId)?.chart;
      return createChartPointRenderViewModel({data: s.snapshot().workbook.chartData(objectId), chart: {type: chart?.type, categoryStyles: chart?.categoryStyles}, fallbackTitle: "Chart"});
    };
    const visible = () => s.snapshot().workbook.chartData(objectId)?.categories.map(category => ({index: category.index, name: category.text}));
    expect(visible()).toEqual([{index: 0, name: "A"}, {index: 2, name: "C"}]);
    expect(render().legendItems).toMatchObject([{categoryIndex: 0, color: "#aa0000", name: "A"}, {categoryIndex: 2, color: "#0000aa", name: "C"}]);
    // The current editor retains hidden categories so their colors remain editable.
    expect(editor.read()?.categoryItems).toEqual([
      {color: "#aa0000", index: 0, name: "A"}, {color: "#00aa00", index: 1, name: "B"}, {color: "#0000aa", index: 2, name: "C"},
    ]);
    const before = s.snapshot().workbook.document();
    expect(await editor.commands.setCategoryColor(objectId, 2, "#123456")).toBe(true);
    expect(s.snapshot().workbook.object(objectId)?.chart?.categoryStyles).toEqual([{sourceLine: {sheetId, range: {start: {row: 1, col: 0}, end: {row: 1, col: 1}}}, color: "#aa0000"}, {sourceLine: {sheetId, range: {start: {row: 2, col: 0}, end: {row: 2, col: 1}}}, color: "#00aa00"}, {sourceLine: {sheetId, range: {start: {row: 3, col: 0}, end: {row: 3, col: 1}}}, color: "#123456"}]);
    const after = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
    await s.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: false}]});
    expect(await s.execute({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, criteria: {0: {type: "notEquals", value: "B"}}})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true});
    expect(visible()).toEqual([{index: 0, name: "A"}, {index: 2, name: "C"}]);
    expect(render().legendItems).toMatchObject([{categoryIndex: 0, color: "#aa0000", name: "A"}, {categoryIndex: 2, color: "#123456", name: "C"}]);
    expect(editor.read()?.categoryItems).toEqual([
      {color: "#aa0000", index: 0, name: "A"}, {color: "#00aa00", index: 1, name: "B"}, {color: "#123456", index: 2, name: "C"},
    ]);
  } finally {editor.dispose(); s.dispose();}
});
it("keeps original Pie single-series rejection and permits multiple Doughnut series", async () => {
  const s = await fixture("Month\tRevenue\tCost\tPlan\nJan\t10\t4\t12\nFeb\t15\t6\t18", "A1:C3"), editor = createWorkbookChartEditor(s, objectId);
  try {
    editor.read(); expect(await editor.commands.setType(objectId, "pie")).toBe(true);
    expect(editor.read()?.series).toHaveLength(2);
    expect(s.snapshot().workbook.chartData(objectId)?.series).toHaveLength(1);
    const before = s.snapshot(), source = {sheetId, range: {start: {row: 1, col: 3}, end: {row: 2, col: 3}}};
    await expect(editor.commands.addSeries(objectId, source)).rejects.toThrow();
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    editor.read(); expect(await editor.commands.setType(objectId, "doughnut")).toBe(true); editor.read();
    expect(await editor.commands.addSeries(objectId, source, {name: "Plan"})).toBe(true);
    expect(s.snapshot().workbook.chartData(objectId)?.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue)})))
      .toEqual([{name: "Revenue", values: [10, 15]}, {name: "Cost", values: [4, 6]}, {name: "Plan", values: [12, 18]}]);
    const after = s.snapshot().workbook.document();
    await s.undo(); await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  } finally {editor.dispose(); s.dispose();}
});
