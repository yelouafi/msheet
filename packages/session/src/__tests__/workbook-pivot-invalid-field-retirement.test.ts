import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, type WorkbookSessionCommand} from "../runtime";

it("rejects malformed, missing-owner, missing-item and stale field commands without mutation", async () => {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    await s.clearHistory();
    const rejected = async (command: unknown, code: string) => {
      const before = s.snapshot();
      expect(await s.execute(command as WorkbookSessionCommand)).toMatchObject({status: "rejected", code});
      expect(s.snapshot().workbook).toBe(before.workbook);
      expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(s.snapshot().history).toEqual(before.history);
      expect(s.snapshot().selection).toEqual(before.selection);
      expect(s.snapshot().pendingCommandCount).toBe(0);
    };
    await rejected({kind: "nope"}, "unknownCommand");
    await rejected({kind: "session.editPivotField", pivotId: "missing", sheetId: "sheet-1", expectedRevision: s.snapshot().workbook.revision,
      edit: {kind: "add", fieldId: "field", area: "rows"}}, "unavailable");
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    try {
      if (!model.enabled) throw Error("Expected source");
      expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});
    } finally {insertion.dispose();}
    const created = s.snapshot(), editor = getWorkbookPivotEditorReadModel(created)!;
    const remove = editor.areas.find(area => area.area === "rows")!.items[0].removeCommand!;
    await rejected({...remove, edit: {kind: "remove", itemId: "missing", area: "rows"}}, "invalidPivotField");
    await rejected({...remove, edit: {kind: "nope"}}, "invalidPivotField");
    await rejected({...remove, edit: {kind: "add", fieldId: "missing", area: "rows"}}, "invalidPivotField");
    await rejected({...remove, edit: {kind: "remove", itemId: "field-1", area: "bogus"}}, "invalidPivotField");
    expect(await s.execute(remove)).toMatchObject({status: "committed"});
    const after = s.snapshot();
    await rejected(remove, "staleRevision");
    expect(after.workbook.pivotEditor(editor.pivotId)!.report.definition.rowFieldIds).toEqual([]);
    expect(after.history.undoDepth).toBe(created.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(created.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
