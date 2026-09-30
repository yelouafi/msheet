import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel} from "../runtime";
import type {WorkbookPivotPresentationPatch} from "../workbook-pivot-presentation";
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
it("preserves the original grand-total visibility, retained aggregates and exact history", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), before = s.snapshot().workbook.document();
    const result = () => s.snapshot().workbook.document().results.pivots[initial.pivotId];
    const total = () => s.snapshot().workbook.cell(initial.sheetId, {row: 3, col: 0})?.value ?? null;
    expect(initial.presentation.grandTotals.mode).toBe("rowsAndColumns");
    expect(initial.presentation.grandTotals.options.map(option => option.mode)).toEqual(["rowsAndColumns", "rowsOnly", "columnsOnly", "off"]);
    expect(total()).toBe("Grand Total");
    expect(result().layout).toMatchObject({width: 3, height: 4});
    expect(await s.execute(initial.presentation.grandTotals.options.find(option => option.mode === "off")!.command!)).toMatchObject({status: "committed"});
    expect(read().report.definition.grandTotalMode).toBe("off");
    expect(result().layout).toMatchObject({width: 3, height: 3});
    expect(total()).toBeNull();
    expect(result().result.cells).toEqual(expect.arrayContaining([expect.objectContaining({role: "grandTotal", coordinates: {
      row: [], column: [], measureId: initial.report.definition.measures[0].id,
    }})]));
    const after = s.snapshot();
    expect(after.history.undoDepth).toBe(2);
    expect(read().presentation.grandTotals.mode).toBe("off");
    expect(await s.execute(read().presentation.grandTotals.options.find(option => option.mode === "off")!.command!)).toMatchObject({status: "unchanged"});
    expect(s.snapshot().history.undoDepth).toBe(2);
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    await s.undo();
    expect(read().report.definition.grandTotalMode).toBe("rowsAndColumns");
    expect(total()).toBe("Grand Total");
    expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo();
    expect(read().report.definition.grandTotalMode).toBe("off");
    expect(total()).toBeNull();
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    const model = read(), rejectedBefore = s.snapshot();
    expect(await s.execute({kind: "session.patchPivotPresentation", pivotId: model.pivotId, sheetId: model.sheetId,
      expectedRevision: model.expectedRevision, patch: {grandTotalMode: "invalid"} as unknown as WorkbookPivotPresentationPatch,
    })).toMatchObject({status: "rejected", code: "invalidPivotPresentation"});
    expect(s.snapshot().workbook).toBe(rejectedBefore.workbook);
    expect(s.snapshot().history).toEqual(rejectedBefore.history);
  } finally {s.dispose();}
});
it("preserves the original style presets, banding options and exact history", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    expect(read().report.definition.style).toEqual({styleId: "lightGreen", showRowHeaders: true, showColumnHeaders: true, bandedRows: true, bandedColumns: false});
    expect(read().presentation.style).toMatchObject({styleId: "lightGreen",
      presets: [{styleId: "none"}, {styleId: "lightGreen"}, {styleId: "mediumGreen"}],
      options: [{id: "showRowHeaders", checked: true}, {id: "showColumnHeaders", checked: true}, {id: "bandedRows", checked: true}, {id: "bandedColumns", checked: false}],
    });
    expect(await s.execute(read().presentation.style.presets.find(preset => preset.styleId === "mediumGreen")!.command!)).toMatchObject({status: "committed"});
    const beforeBanding = s.snapshot().workbook.document();
    expect(await s.execute(read().presentation.style.options.find(option => option.id === "bandedColumns")!.command!)).toMatchObject({status: "committed"});
    expect(read().report.definition.style).toMatchObject({styleId: "mediumGreen", bandedRows: true, bandedColumns: true});
    const after = s.snapshot();
    expect(after.history.undoDepth).toBe(3);
    await s.undo();
    expect(read().presentation.style.styleId).toBe("mediumGreen");
    expect(read().presentation.style.options.find(option => option.id === "bandedColumns")?.checked).toBe(false);
    expect(s.snapshot().workbook.document()).toEqual(beforeBanding);
    await s.redo();
    expect(read().presentation.style.styleId).toBe("mediumGreen");
    expect(read().presentation.style.options.find(option => option.id === "bandedColumns")?.checked).toBe(true);
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    const model = read(), rejectedBefore = s.snapshot();
    expect(await s.execute({kind: "session.patchPivotPresentation", pivotId: model.pivotId, sheetId: model.sheetId,
      expectedRevision: model.expectedRevision, patch: {style: {styleId: "neon"}} as unknown as WorkbookPivotPresentationPatch,
    })).toMatchObject({status: "rejected", code: "invalidPivotPresentation"});
    expect(s.snapshot().workbook).toBe(rejectedBefore.workbook);
    expect(s.snapshot().history).toEqual(rejectedBefore.history);
  } finally {s.dispose();}
});
