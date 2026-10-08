import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel} from "../runtime";
import type {WorkbookSessionCommand} from "../runtime";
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
it("refreshes the original retained sales values and deletes/restores the report and last source", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), id = initial.pivotId, sourceId = initial.source.id;
    const value = () => s.snapshot().workbook.cell(initial.sheetId, {row: 1, col: 2})?.value;
    expect(initial.refreshCommand).toMatchObject({kind: "session.refreshPivot", pivotId: id});
    expect(initial.deleteCommand).toMatchObject({kind: "session.deletePivot", pivotId: id});
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "25"}]})).toMatchObject({status: "committed"});
    expect(value()).toEqual({kind: "number", value: 20});
    const beforeRefresh = s.snapshot();
    expect(await s.execute(read().refreshCommand!)).toMatchObject({status: "committed"});
    const refreshed = s.snapshot();
    expect(value()).toEqual({kind: "number", value: 25});
    expect(refreshed.workbook.document().results.pivots[id].resultRevision).toBe(2);
    expect(read().source.revision).toBe(2);
    expect(refreshed.history.undoDepth).toBe(beforeRefresh.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(beforeRefresh.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(refreshed.workbook.document());
    const invalidBefore = s.snapshot();
    expect(await s.execute({kind: "nope"} as unknown as WorkbookSessionCommand)).toMatchObject({status: "rejected", code: "unknownCommand"});
    expect(s.snapshot().workbook).toBe(invalidBefore.workbook); expect(s.snapshot().history).toEqual(invalidBefore.history);
    const deletion = read().deleteCommand!;
    expect(await s.execute(deletion)).toMatchObject({status: "committed"});
    const deleted = s.snapshot();
    expect(deleted.workbook.document().pivotTables[id]).toBeUndefined();
    expect(deleted.workbook.document().pivotSources[sourceId]).toBeUndefined();
    expect(getWorkbookPivotEditorReadModel(deleted)).toBeNull();
    await s.undo();
    expect(s.snapshot().workbook.document()).toEqual(refreshed.workbook.document());
    expect(s.snapshot().workbook.document().results.pivots[id].resultRevision).toBe(2);
    expect(read().source.revision).toBe(2); expect(value()).toEqual({kind: "number", value: 25});
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(deleted.workbook.document());
    const missingBefore = s.snapshot();
    expect(await s.execute({...deletion, expectedRevision: missingBefore.workbook.revision})).toMatchObject({status: "rejected"});
    expect(s.snapshot().workbook).toBe(missingBefore.workbook); expect(s.snapshot().history).toEqual(missingBefore.history);
  } finally {s.dispose();}
});
it("preserves automatic/manual source policy and refresh-all values with exact history", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), before = s.snapshot();
    const value = () => s.snapshot().workbook.cell(initial.sheetId, {row: 1, col: 2})?.value;
    expect(initial.refreshAllCommand).toMatchObject({kind: "session.refreshAllPivots", pivotId: initial.pivotId});
    expect(initial.source.refreshPolicy).toBe("manual");
    expect(initial.sourceSettings).toMatchObject({automatic: false, refreshCommand: {kind: "session.editPivotSource", edit: {kind: "refreshPolicy", automatic: true}}});
    expect(await s.execute(initial.sourceSettings.refreshCommand!)).toMatchObject({status: "committed"});
    const automatic = s.snapshot();
    expect(automatic.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(read().source.refreshPolicy).toBe("onSourceChange");
    await s.undo(); expect(read().source.refreshPolicy).toBe("manual"); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(read().source.refreshPolicy).toBe("onSourceChange"); expect(s.snapshot().workbook.document()).toEqual(automatic.workbook.document());
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "25"}]})).toMatchObject({status: "committed"});
    await vi.waitFor(() => expect(value()).toEqual({kind: "number", value: 25}));
    expect(read().source.revision).toBe(2);
    expect(read().sourceSettings.automatic).toBe(true);
    expect(read().sourceSettings.refreshCommand).toMatchObject({edit: {kind: "refreshPolicy", automatic: false}});
    expect(await s.execute(read().sourceSettings.refreshCommand!)).toMatchObject({status: "committed"});
    expect(read().source.refreshPolicy).toBe("manual");
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "27"}]})).toMatchObject({status: "committed"});
    expect(value()).toEqual({kind: "number", value: 25});
    const beforeAll = s.snapshot();
    expect(await s.execute(read().refreshAllCommand!)).toMatchObject({status: "committed"});
    const afterAll = s.snapshot();
    expect(value()).toEqual({kind: "number", value: 27}); expect(read().source.revision).toBe(3);
    expect(afterAll.history.undoDepth).toBe(beforeAll.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(beforeAll.workbook.document()); expect(value()).toEqual({kind: "number", value: 25});
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(afterAll.workbook.document()); expect(value()).toEqual({kind: "number", value: 27});
  } finally {s.dispose();}
});
