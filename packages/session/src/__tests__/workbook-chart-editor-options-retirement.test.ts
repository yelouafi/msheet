import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookChartEditor, getWorkbookChartInsertionReadModel, type WorkbookSession} from "../runtime";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
async function insert(s: WorkbookSession) {
  const model = getWorkbookChartInsertionReadModel(s.snapshot());
  if (!model.enabled) throw Error("Expected insertion");
  expect(await s.execute({kind: "session.insertChart", expectedRevision: model.expectedRevision,
    definition: {...model.definition, anchor: {cell: model.preferredCell, offsetX: 12, offsetY: 12, width: 420, height: 260}}}))
    .toMatchObject({status: "committed"});
  const id = s.snapshot().selectedSheetObjectId;
  if (!id) throw Error("Expected selected chart");
  return id;
}
it("preserves original wide, contiguous, empty and cross-sheet source defaults", async () => {
  const s = create();
  try {
    await s.pasteText("Month\tJan\tFeb\tMar\nRevenue\t10\t15\t20"); s.goTo("A1:D2");
    const wide = await insert(s);
    expect(s.snapshot().workbook.object(wide)?.chart?.source).toMatchObject({orientation: "rows"});
    s.goTo("B2"); const expanded = await insert(s);
    expect(s.snapshot().workbook.object(expanded)?.chart?.source).toMatchObject({orientation: "rows", range: {start: {row: 0, col: 0}, end: {row: 1, col: 3}}});
    s.goTo("G11"); const empty = await insert(s), editor = createWorkbookChartEditor(s, empty);
    try {
      expect(s.snapshot().workbook.object(empty)?.chart?.source).toBeUndefined();
      expect(editor.read()).toMatchObject({objectId: empty, sourceRangeText: "", sourceSheetId: null});
      const blank = s.snapshot().workbook.document();
      expect(await editor.commands.setSourceRange(empty, {start: {row: 0, col: 0}, end: {row: 1, col: 3}})).toBe(true);
      expect(s.snapshot().workbook.object(empty)?.chart?.source).toMatchObject({orientation: "rows"}); editor.read();
      expect(await editor.commands.setSourceRange(empty, {start: {row: 0, col: 0}, end: {row: 3, col: 1}})).toBe(true);
      expect(s.snapshot().workbook.object(empty)?.chart?.source).toMatchObject({orientation: "rows"});
      const replaced = s.snapshot().workbook.document();
      await s.undo(); await s.undo(); expect(s.snapshot().workbook.document()).toEqual(blank);
      await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(replaced);
      await s.execute({kind: "sheet.create", name: "Other"}); editor.read();
      const before = s.snapshot().workbook.document();
      expect(await editor.commands.setSourceRange(empty, {start: {row: 2, col: 2}, end: {row: 5, col: 3}}, "sheet-2")).toBe(true);
      expect(s.snapshot().workbook.object(empty)?.chart?.source).toMatchObject({orientation: "rows", sheetId: "sheet-2"});
      const after = s.snapshot().workbook.document();
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
    } finally {editor.dispose();}
  } finally {s.dispose();}
});
it("preserves original chart display defaults and patches with exact history", async () => {
  const s = create();
  try {
    await s.pasteText("Jan\t10"); s.goTo("A1:B1"); const id = await insert(s), editor = createWorkbookChartEditor(s, id);
    try {
      expect(editor.read()).toMatchObject({dataLabels: false, showCategoryAxis: true, showGridlines: true, showLegend: true, showValueAxis: true});
      const before = s.snapshot().workbook.document();
      expect(await editor.commands.updateDisplayOptions(id, {dataLabels: true, showGridlines: false, showValueAxis: false})).toBe(true);
      expect(editor.read()).toMatchObject({dataLabels: true, showCategoryAxis: true, showGridlines: false, showValueAxis: false});
      const after = s.snapshot().workbook.document();
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
    } finally {editor.dispose();}
  } finally {s.dispose();}
});
it("retains original table/named sources and advanced chart editor options", async () => {
  const s = create();
  try {
    await s.pasteText("Month\tRevenue\nJan\t10\nFeb\t15");
    expect(await s.execute({kind: "table.create", sheetId, name: "Sales", hasHeaders: true, start: {row: 0, col: 0}, end: {row: 2, col: 1}})).toMatchObject({status: "committed"});
    expect(await s.dispatchNamedRangeCommand({kind: "createNamedRange", name: "ChartData", scope: {kind: "workbook"}, reference: "A1:B3"})).toMatchObject({ok: true});
    s.goTo("A1:B3"); const id = await insert(s), editor = createWorkbookChartEditor(s, id);
    const table = s.snapshot().workbook.tables["table-1"], columnIds = table.columns.map(column => column.id);
    try {
      editor.read();
      expect(await editor.commands.updateSource(id, {kind: "table", tableId: table.id, columnIds, orientation: "columns"})).toBe(true);
      const before = s.snapshot().workbook.document();
      const edits = [
        () => editor.commands.updateAxis(id, "primaryValue", {majorUnit: 5, maximum: 20, minimum: 0}),
        () => editor.commands.updateDataLabels(id, {position: "outsideEnd", showCategoryName: true, showValue: true}),
        () => editor.commands.updateDataOptions(id, {blankCellMode: "connect", includeHiddenRows: false}),
        () => editor.commands.updateLegend(id, {overlay: true, position: "top"}),
        () => editor.commands.setSeriesAxisGroup(id, 0, "secondary"),
        () => editor.commands.setSeriesType(id, 0, "line"),
        () => editor.commands.setSeriesRange(id, 0, "xValues", {sheetId, range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}}),
        () => editor.commands.updateDisplayOptions(id, {showTitle: false}),
        () => editor.commands.updateStyle(id, {palette: ["#123456", "#abcdef"]}),
      ];
      for (const edit of edits) {editor.read(); expect(await edit()).toBe(true);}
      expect(editor.read()).toMatchObject({axes: {primaryValue: {majorUnit: 5, maximum: 20, minimum: 0}},
        dataLabelOptions: {position: "outsideEnd", showCategoryName: true, showValue: true}, dataOptions: {blankCellMode: "connect", includeHiddenRows: false},
        legend: {overlay: true, position: "top"}, namedRangeSourceOptions: [{name: "ChartData", sheetId, sheetName: "Sheet1"}],
        series: [{axisGroup: "secondary", chartTypeOverride: "line", xValuesRangeText: "A2:A3", xValuesSheetId: sheetId}],
        showTitle: false, sourceKind: "table", sourceTableColumnIds: columnIds, sourceTableId: table.id,
        style: {palette: ["#123456", "#abcdef"]}, tableSourceOptions: [{id: table.id, name: table.name, sheetId, sheetName: "Sheet1"}]});
      const after = s.snapshot().workbook.document();
      for (const _ of edits) await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
      for (const _ of edits) await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
      editor.read(); expect(await editor.commands.updateSource(id, {kind: "namedRange", name: "ChartData", orientation: "rows"})).toBe(true);
      expect(editor.read()).toMatchObject({sourceKind: "namedRange", sourceNamedRangeName: "ChartData", sourceOrientation: "rows"});
      const named = s.snapshot().workbook.document();
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(after);
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(named);
    } finally {editor.dispose();}
  } finally {s.dispose();}
});
