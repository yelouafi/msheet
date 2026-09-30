import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookActivePivotReport, getWorkbookPivotEditorReadModel, getWorkbookCellReadModel, getWorkbookPivotFieldHeaderReadModels, getWorkbookPivotReportFilterHeaders} from "../runtime";

it("creates the original empty range-backed report with unassigned fields and editable anchor", async () => {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    await s.clearHistory();
    const before = s.snapshot(), insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    try {
      expect(model).toMatchObject({enabled: true, sourceSheetId: "sheet-1", sourceLabel: "'Sheet1'!A1:C3",
        source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}},
        destinations: [{id: "sheet-1", name: "Sheet1", enabled: true}],
        fields: [{id: "field-1", name: "Region", kind: "text"}, {id: "field-2", name: "Units", kind: "number"}, {id: "field-3", name: "Sales", kind: "number"}],
      });
      if (!model.enabled) throw Error("Expected source");
      expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "empty", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});
    } finally {insertion.dispose();}
    const after = s.snapshot(), report = getWorkbookActivePivotReport(after)!;
    expect(report).toMatchObject({id: "pivot-1", sheetId: "sheet-2", name: "PivotTable1", anchor: {row: 0, col: 0}});
    expect(after.activeSheetId).toBe(report.sheetId);
    expect(after.selection.activeCell).toEqual({row: 0, col: 0});
    const editor = getWorkbookPivotEditorReadModel(after)!;
    expect(editor).toMatchObject({enabled: true, pivotId: report.id, report: {definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: []}},
      sourceSettings: {sheetId: "sheet-1", range: "A1:C3"},
      fields: [{name: "Region", kind: "text"}, {name: "Units", kind: "number"}, {name: "Sales", kind: "number"}],
      areas: [{area: "filters", items: []}, {area: "columns", items: []}, {area: "rows", items: []}, {area: "values", items: []}],
      presentation: {grandTotals: {mode: "rowsAndColumns", options: [{mode: "rowsAndColumns"}, {mode: "rowsOnly"}, {mode: "columnsOnly"}, {mode: "off"}]}},
    });
    expect(editor.fields.every(field => field.addCommands.some(option => option.command !== null))).toBe(true);
    const range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
    expect(report.range).toEqual(range);
    expect(after.workbook.document().results.pivots[report.id].layout.cells).toMatchObject([{role: "blank", offset: {row: 0, col: 0}}]);
    expect(after.workbook.cell(report.sheetId, range.start)?.value ?? null).toBeNull();
    expect(getWorkbookCellReadModel(after, range.start)).toMatchObject({coord: range.start, display: {text: ""}, pivotTableStyle: {role: "blank"}});
    expect(getWorkbookPivotFieldHeaderReadModels(after, range)).toEqual([]);
    expect(getWorkbookPivotReportFilterHeaders(after, range)).toEqual([]);
    expect(after.history.undoDepth).toBe(1);
    s.goTo("J11"); expect(getWorkbookActivePivotReport(s.snapshot())).toBeNull();
    expect(getWorkbookPivotEditorReadModel(s.snapshot())).toBeNull();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
