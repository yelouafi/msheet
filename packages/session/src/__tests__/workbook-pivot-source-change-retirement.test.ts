import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel} from "../runtime";
async function fixture(replacement = true) {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    if (replacement) {
      s.selectCell("sheet-1", {row: 0, col: 4});
      expect(await s.pasteText("Sales\tRegion\tUnits\n40\tEast\t4\n60\tWest\t6\n80\tEast\t8")).toMatchObject({status: "committed"});
    }
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return s;
  } catch (error) {s.dispose(); throw error;}
}
it("changes the original reordered source without losing field identity and restores exact history", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), before = s.snapshot().workbook.document();
    const fieldIds = ["Region", "Units", "Sales"].map(name => initial.fields.find(field => field.name === name)!.id);
    expect(initial.sourceSettings).toMatchObject({sheetId: "sheet-1", range: "A1:C3"});
    expect(await s.execute({...initial.sourceSettings.target!, edit: {kind: "range", sheetId: "sheet-1", range: "$E$1:$G$4"}})).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(read().source).toMatchObject({kind: "range", sheetId: "sheet-1", revision: 2,
      range: {start: {row: 0, col: 4}, end: {row: 3, col: 6}}, fieldIds: [fieldIds[2], fieldIds[0], fieldIds[1]]});
    expect(after.workbook.document().results.pivots[initial.pivotId].resultRevision).toBe(2);
    expect(read().report.definition).toMatchObject({rowFieldIds: [fieldIds[0]], measures: [{sourceFieldId: fieldIds[1]}, {sourceFieldId: fieldIds[2]}]});
    const value = (row: number, col: number) => s.snapshot().workbook.cell(initial.sheetId, {row, col})?.value;
    expect(value(0, 0)).toBe("Region"); expect(value(1, 0)).toBe("East");
    expect(value(1, 1)).toEqual({kind: "number", value: 12}); expect(value(1, 2)).toEqual({kind: "number", value: 120});
    expect(value(3, 1)).toEqual({kind: "number", value: 18}); expect(value(3, 2)).toEqual({kind: "number", value: 180});
    expect(read().sourceSettings).toMatchObject({sheetId: "sheet-1", range: "E1:G4"});
    expect(after.history.undoDepth).toBe(2);
    await s.undo();
    expect(read().source).toMatchObject({revision: 1, range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds});
    expect(value(1, 1)).toEqual({kind: "number", value: 2}); expect(value(1, 2)).toEqual({kind: "number", value: 20});
    expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo();
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(value(1, 1)).toEqual({kind: "number", value: 12}); expect(value(1, 2)).toEqual({kind: "number", value: 120});
  } finally {s.dispose();}
});
it("preserves automatic refresh through the original reordered source change", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read();
    expect(await s.execute(initial.sourceSettings.refreshCommand!)).toMatchObject({status: "committed"});
    expect(await s.execute({...read().sourceSettings.target!, edit: {kind: "range", sheetId: "sheet-1", range: "$E$1:$G$4"}})).toMatchObject({status: "committed"});
    expect(read().source.refreshPolicy).toBe("onSourceChange");
    expect(s.snapshot().workbook.document().results.pivots[initial.pivotId].sourceSnapshot.source.refreshPolicy).toBe("onSourceChange");
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 4, input: "50"}]})).toMatchObject({status: "committed"});
    await vi.waitFor(() => expect(s.snapshot().workbook.cell(initial.sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 130}));
    expect(read().sourceSettings.automatic).toBe(true);
    expect(read().source.refreshPolicy).toBe("onSourceChange");
  } finally {s.dispose();}
});
it("preserves the original report on invalid, empty and incompatible sources", async () => {
  const s = await fixture(false);
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read();
    const change = (sheetId: string, range: string) => s.execute({...read().sourceSettings.target!, edit: {kind: "range", sheetId, range}});
    for (const [sheetId, range] of [["missing-sheet", "A1:C3"], ["sheet-1", ""], ["sheet-1", "A0:C3"]]) {
      const before = s.snapshot();
      expect(await change(sheetId, range)).toMatchObject({status: "rejected", code: "invalidPivotSource"});
      expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    }
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 4, input: "Region"}, {row: 0, col: 5, input: "Units"}]})).toMatchObject({status: "committed"});
    let before = s.snapshot();
    expect(await change("sheet-1", "E1:F1")).toMatchObject({status: "rejected", code: "invalidPivotSource"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 4, input: "East"}, {row: 1, col: 5, input: "9"}, {row: 2, col: 4, input: "West"}, {row: 2, col: 5, input: "10"}]})).toMatchObject({status: "committed"});
    before = s.snapshot();
    expect(await change("sheet-1", "E1:F3")).toMatchObject({status: "rejected"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(read().source).toEqual(initial.source);
    expect(s.snapshot().workbook.document().results.pivots[initial.pivotId].resultRevision).toBe(1);
    expect(s.snapshot().workbook.cell(initial.sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 2});
    expect(s.snapshot().workbook.cell(initial.sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 20});
    expect(await change("sheet-1", "A1:C3")).toMatchObject({status: "unchanged"});
    expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().history).toEqual(before.history);
  } finally {s.dispose();}
});
