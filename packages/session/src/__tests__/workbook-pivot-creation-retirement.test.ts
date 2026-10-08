import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel} from "../runtime";
async function fixture(table = false) {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    if (table) expect(await s.execute({kind: "table.create", sheetId: "sheet-1", name: "Table1", start: {row: 0, col: 0}, end: {row: 2, col: 2}, hasHeaders: true})).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    await s.clearHistory();
    return s;
  } catch (error) {s.dispose(); throw error;}
}
it("uses the containing table durably and treats its unchanged source range as a no-op", async () => {
  const s = await fixture(true), insertion = createWorkbookPivotInsertion(s);
  try {
    const table = Object.values(s.snapshot().workbook.tables)[0], model = insertion.read();
    expect(model).toMatchObject({enabled: true, source: {kind: "table", tableId: table.id}, sourceLabel: table.name,
      fields: table.columns.map((column, i) => ({id: column.id, name: ["Region", "Units", "Sales"][i]})),
    });
    if (!model.enabled) throw Error("Expected source");
    expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});
    const editor = getWorkbookPivotEditorReadModel(s.snapshot())!, source = editor.source;
    expect(source).toMatchObject({kind: "table", tableId: table.id, refreshPolicy: "manual", revision: 1});
    expect(source.id).toBeTruthy();
    expect(editor.sourceSettings).toMatchObject({sheetId: "sheet-1", range: "A1:C3"});
    const before = s.snapshot();
    expect(await s.execute({...editor.sourceSettings.target!, edit: {kind: "range", sheetId: editor.sourceSettings.sheetId, range: editor.sourceSettings.range}})).toMatchObject({status: "unchanged"});
    expect(s.snapshot().workbook.document().pivotSources[source.id]).toEqual(source);
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().history.undoDepth).toBe(1);
  } finally {insertion.dispose(); s.dispose();}
});
it.each([false, true])("owns creation as one history entry and preserves destination ownership (existing=%s)", async existing => {
  const s = await fixture(), insertion = createWorkbookPivotInsertion(s);
  try {
    const model = insertion.read(); if (!model.enabled) throw Error("Expected source");
    const before = s.snapshot();
    expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: existing
      ? {kind: "existingSheet", sheetId: "sheet-1", anchor: "$E$1"} : {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});
    const after = s.snapshot(), editor = getWorkbookPivotEditorReadModel(after)!;
    const sheetId = editor.report.sheetId, anchor = {row: 0, col: existing ? 4 : 0};
    expect(after.history.undoDepth).toBe(1);
    expect(editor.report.anchor).toEqual(anchor);
    expect(after.activeSheetId).toBe(sheetId); expect(after.selection.activeCell).toEqual(anchor);
    expect(after.workbook.sheets.map(sheet => sheet.id)).toEqual(existing ? ["sheet-1"] : ["sheet-1", sheetId]);
    expect(after.workbook.cell(sheetId, anchor)?.value).toBe("Region");
    expect(after.workbook.cell(sheetId, {row: 1, col: anchor.col + 2})?.value).toEqual({kind: "number", value: 20});
    await s.undo();
    const undone = s.snapshot();
    expect(undone.workbook.document().pivotTables).toEqual({}); expect(undone.workbook.document().pivotSources).toEqual({});
    expect(undone.workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-1"]);
    expect(undone.workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("Region");
    expect(undone.workbook.cell("sheet-1", {row: 0, col: 4})).toBeUndefined();
    expect(undone.workbook.document()).toEqual(before.workbook.document());
    expect(undone.selection).toEqual(before.selection);
    await s.redo();
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(s.snapshot().workbook.document().pivotTables[editor.pivotId]).toMatchObject({sheetId, sourceId: editor.source.id, anchor});
    expect(s.snapshot().workbook.document().pivotSources[editor.source.id]).toEqual(editor.source);
    expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: anchor.col + 2})?.value).toEqual({kind: "number", value: 20});
  } finally {insertion.dispose(); s.dispose();}
});
it("rejects the original invalid destinations and source collision without history or owners", async () => {
  const s = await fixture(), insertion = createWorkbookPivotInsertion(s);
  try {
    const before = s.snapshot();
    for (const [sheetId, anchor] of [["sheet-1", "A0"], ["sheet-1", ""], ["missing-sheet", "E1"], ["sheet-1", "A1"]]) {
      const result = await insertion.submit({name: "PivotTable1", initialFieldPlacement: "empty", destination: {kind: "existingSheet", sheetId, anchor}});
      expect(result).toMatchObject({status: "rejected", ...(anchor === "A1" ? {code: "pivotCollision", blocking: {kind: "source"}} : {code: "invalidPivotDestination"})});
      expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
      expect(s.snapshot().selection).toEqual(before.selection);
    }
    expect(s.snapshot().workbook.document().pivotTables).toEqual({}); expect(s.snapshot().workbook.document().pivotSources).toEqual({});
    expect(s.snapshot().history.undoDepth).toBe(0);
  } finally {insertion.dispose(); s.dispose();}
});
