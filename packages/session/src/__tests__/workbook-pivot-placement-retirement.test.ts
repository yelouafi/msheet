import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel} from "../runtime";
async function fixture() {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return s;
  } catch (error) {s.dispose(); throw error;}
}
it("moves the original sales report with retained results and exact history", async () => {
  const s = await fixture();
  try {
    const initial = getWorkbookPivotEditorReadModel(s.snapshot())!, id = initial.pivotId, originalSheetId = initial.sheetId;
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot(), id)!;
    expect(initial.placement).toMatchObject({sheetId: originalSheetId, anchor: "A1", target: {kind: "session.movePivotReport", pivotId: id},
      destinations: [{id: "sheet-1", name: "Sheet1", enabled: true}, {id: originalSheetId, name: s.snapshot().workbook.sheet(originalSheetId).name, enabled: true}]});
    const before = s.snapshot().workbook.document();
    expect(await s.execute({...initial.placement.target!, destinationSheetId: "sheet-1", anchor: "E6"})).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.document().results.pivots[id].resultRevision).toBe(1);
    expect(read().report).toMatchObject({sheetId: "sheet-1", anchor: {row: 5, col: 4}});
    expect(after.workbook.cell(originalSheetId, {row: 0, col: 0})).toBeUndefined();
    expect(after.workbook.cell("sheet-1", {row: 5, col: 4})?.value).toBe("Region");
    expect(after.workbook.cell("sheet-1", {row: 6, col: 6})?.value).toEqual({kind: "number", value: 20});
    expect(after.activeSheetId).toBe("sheet-1"); expect(after.selection.activeCell).toEqual({row: 5, col: 4}); expect(after.history.undoDepth).toBe(2);
    await s.undo();
    expect(s.snapshot().workbook.document().results.pivots[id].resultRevision).toBe(1);
    expect(read().report).toMatchObject({sheetId: originalSheetId, anchor: {row: 0, col: 0}});
    expect(s.snapshot().workbook.cell(originalSheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 20});
    expect(s.snapshot().workbook.cell("sheet-1", {row: 5, col: 4})).toBeUndefined();
    expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(read().report).toMatchObject({sheetId: "sheet-1", anchor: {row: 5, col: 4}});
    expect(s.snapshot().workbook.cell("sheet-1", {row: 6, col: 6})?.value).toEqual({kind: "number", value: 20});
  } finally {s.dispose();}
});
it("duplicates retained sales results with one shared source and exact redo until explicit refresh", async () => {
  const s = await fixture();
  try {
    const initial = getWorkbookPivotEditorReadModel(s.snapshot())!, id = initial.pivotId, sheetId = initial.sheetId;
    expect(initial.duplicateAnchor).toBe("A6");
    expect(initial.duplicateTarget).toMatchObject({kind: "session.duplicatePivotReport", pivotId: id});
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "25"}]})).toMatchObject({status: "committed"});
    const model = getWorkbookPivotEditorReadModel(s.snapshot(), id)!, before = s.snapshot();
    expect(await s.execute({...model.duplicateTarget!, name: "PivotTable2", destinationSheetId: sheetId, anchor: model.duplicateAnchor})).toMatchObject({status: "committed"});
    const after = s.snapshot(), duplicate = getWorkbookPivotEditorReadModel(after)!;
    expect(duplicate.pivotId).not.toBe(id);
    expect(after.workbook.document().results.pivots[duplicate.pivotId].resultRevision).toBe(1);
    expect(duplicate.report).toMatchObject({name: "PivotTable2", sourceId: initial.source.id, sheetId, anchor: {row: 5, col: 0}});
    expect(Object.keys(after.workbook.document().pivotSources)).toEqual([initial.source.id]);
    expect(after.workbook.cell(sheetId, {row: 6, col: 2})?.value).toEqual({kind: "number", value: 20});
    expect(after.activeSheetId).toBe(sheetId); expect(after.selection.activeCell).toEqual({row: 5, col: 0});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo();
    expect(s.snapshot().workbook.document().pivotTables[duplicate.pivotId]).toBeUndefined();
    expect(s.snapshot().workbook.document().pivotTables[id]).toBeDefined();
    expect(s.snapshot().workbook.document().pivotSources[initial.source.id]).toBeDefined();
    expect(s.snapshot().workbook.cell(sheetId, {row: 5, col: 0})).toBeUndefined();
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo();
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    // Exact history preserves the copied manual snapshot; refresh is explicit.
    expect(s.snapshot().workbook.cell(sheetId, {row: 6, col: 2})?.value).toEqual({kind: "number", value: 20});
    expect(await s.execute({kind: "pivot.refresh", pivotIds: [duplicate.pivotId]})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 6, col: 2})?.value).toEqual({kind: "number", value: 25});
  } finally {s.dispose();}
});
it.each(["move", "duplicate"] as const)("keeps original %s failures and no-ops out of history", async operation => {
  const s = await fixture();
  try {
    const initial = getWorkbookPivotEditorReadModel(s.snapshot())!, id = initial.pivotId, sheetId = initial.sheetId;
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot(), id)!;
    if (operation === "move") {
      const before = s.snapshot();
      expect(await s.execute({...initial.placement.target!, destinationSheetId: sheetId, anchor: "A1"})).toMatchObject({status: "unchanged"});
      expect(s.snapshot().history).toEqual(before.history); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
      expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 4, input: "blocker"}]})).toMatchObject({status: "committed"});
    }
    const before = s.snapshot(), model = read();
    const target = operation === "move" ? model.placement.target! : {...model.duplicateTarget!, name: "PivotTable2"};
    const destinationSheetId = operation === "move" ? "sheet-1" : sheetId;
    expect(await s.execute({...target, destinationSheetId, anchor: operation === "move" ? "E6" : "A1"})).toMatchObject({status: "rejected", code: "pivotCollision", blocking: {kind: operation === "move" ? "cell" : "pivot"}});
    expect(await s.execute({...target, destinationSheetId: operation === "move" ? "sheet-1" : "missing-sheet", anchor: operation === "move" ? "A0" : "A1"})).toMatchObject({status: "rejected", code: "invalidPivotDestination"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(Object.keys(s.snapshot().workbook.document().pivotTables)).toEqual([id]);
    expect(read().report).toMatchObject({sheetId, anchor: {row: 0, col: 0}});
    expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 20});
    if (operation === "move") expect(s.snapshot().workbook.cell("sheet-1", {row: 5, col: 4})?.value).toBe("blocker");
  } finally {s.dispose();}
});
