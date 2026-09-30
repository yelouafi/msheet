import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel} from "../runtime";
import type {WorkbookPivotPresentationPatch} from "../workbook-pivot-presentation";
async function fixture(repeated = false) {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText(repeated ? "Region\tCity\tSales\nEast\tBoston\t20\nEast\tCambridge\t10\nWest\tMiami\t30" : "Region\tCity\tSales\nEast\tBoston\t20\nWest\tMiami\t30")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: repeated ? 3 : 2, col: 2}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return s;
  } catch (error) {s.dispose(); throw error;}
}
it("preserves tabular, compact and outline report output and exact history", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), before = s.snapshot().workbook.document();
    const layout = () => s.snapshot().workbook.document().results.pivots[initial.pivotId].layout;
    const cell = (row: number, col: number) => s.snapshot().workbook.cell(initial.sheetId, {row, col});
    const value = (row: number, col: number) => cell(row, col)?.value ?? null;
    expect(initial.presentation.reportLayout).toMatchObject({layout: "tabular", options: [{layout: "compact"}, {layout: "outline"}, {layout: "tabular"}]});
    expect(layout()).toMatchObject({width: 3, height: 4});
    const compact = initial.presentation.reportLayout.options.find(option => option.layout === "compact")!.command!;
    expect(await s.execute(compact)).toMatchObject({status: "committed"});
    expect(read().report.definition.reportLayout).toBe("compact");
    expect(layout()).toMatchObject({width: 2, height: 6});
    expect(value(0, 0)).toBe("Row Labels");
    expect(value(1, 0)).toBe("East");
    expect(value(1, 1)).toBeNull();
    expect(value(2, 0)).toBe("Boston");
    expect(cell(2, 0)?.format?.indent).toBe(3);
    expect(value(2, 1)).toEqual({kind: "number", value: 20});
    const after = s.snapshot();
    expect(read().presentation.reportLayout.layout).toBe("compact");
    // Current descriptors guard revisions; reread to exercise the original no-op.
    expect(await s.execute(read().presentation.reportLayout.options.find(option => option.layout === "compact")!.command!)).toMatchObject({status: "unchanged"});
    expect(s.snapshot().history).toEqual(after.history);
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(await s.execute(compact)).toMatchObject({status: "rejected", code: "staleRevision"});
    await s.undo();
    expect(read().presentation.reportLayout.layout).toBe("tabular");
    expect(layout()).toMatchObject({width: 3, height: 4});
    expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo();
    expect(read().presentation.reportLayout.layout).toBe("compact");
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(await s.execute(read().presentation.reportLayout.options.find(option => option.layout === "outline")!.command!)).toMatchObject({status: "committed"});
    expect(layout()).toMatchObject({width: 3, height: 6});
    expect(value(1, 0)).toBe("East");
    expect(value(2, 0)).toBeNull();
    expect(value(2, 1)).toBe("Boston");
    expect(value(2, 2)).toEqual({kind: "number", value: 20});
    const model = read(), rejectedBefore = s.snapshot();
    expect(await s.execute({kind: "session.patchPivotPresentation", pivotId: model.pivotId, sheetId: model.sheetId,
      expectedRevision: model.expectedRevision, patch: {reportLayout: "stacked"} as unknown as WorkbookPivotPresentationPatch,
    })).toMatchObject({status: "rejected", code: "invalidPivotPresentation"});
    expect(s.snapshot().workbook).toBe(rejectedBefore.workbook);
    expect(s.snapshot().history).toEqual(rejectedBefore.history);
  } finally {s.dispose();}
});
it("preserves repeated labels, hidden-label coordinates and exact history", async () => {
  const s = await fixture(true);
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), before = s.snapshot().workbook.document();
    const value = (row: number, col: number) => s.snapshot().workbook.cell(initial.sheetId, {row, col})?.value ?? null;
    expect(initial.presentation.itemLabels).toMatchObject({repeat: true, isEffective: true, options: [{repeat: true}, {repeat: false}]});
    expect(value(1, 0)).toBe("East");
    expect(value(2, 0)).toBe("East");
    expect(value(2, 1)).toBe("Cambridge");
    expect(await s.execute(initial.presentation.itemLabels.options.find(option => !option.repeat)!.command!)).toMatchObject({status: "committed"});
    expect(read().report.definition.repeatItemLabels).toBe(false);
    expect(value(2, 0)).toBeNull();
    expect(value(2, 1)).toBe("Cambridge");
    expect(value(2, 2)).toEqual({kind: "number", value: 10});
    const after = s.snapshot();
    const layout = after.workbook.document().results.pivots[initial.pivotId].layout;
    expect(layout.cells.find(cell => cell.offset.row === 2 && cell.offset.col === 2)?.coordinates?.row.map(member => member.value)).toEqual(["East", "Cambridge"]);
    expect(await s.execute(read().presentation.itemLabels.options.find(option => !option.repeat)!.command!)).toMatchObject({status: "unchanged"});
    expect(s.snapshot().history).toEqual(after.history);
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    await s.undo();
    expect(read().presentation.itemLabels.repeat).toBe(true);
    expect(value(2, 0)).toBe("East");
    expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo();
    expect(read().presentation.itemLabels.repeat).toBe(false);
    expect(value(2, 0)).toBeNull();
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(await s.execute(read().presentation.reportLayout.options.find(option => option.layout === "compact")!.command!)).toMatchObject({status: "committed"});
    expect(read().presentation.itemLabels).toMatchObject({repeat: false, isEffective: false});
    expect(read().report.definition.repeatItemLabels).toBe(false);
    const model = read(), rejectedBefore = s.snapshot();
    expect(await s.execute({kind: "session.patchPivotPresentation", pivotId: model.pivotId, sheetId: model.sheetId,
      expectedRevision: model.expectedRevision, patch: {repeatItemLabels: "sometimes"} as unknown as WorkbookPivotPresentationPatch,
    })).toMatchObject({status: "rejected", code: "invalidPivotPresentation"});
    expect(s.snapshot().workbook).toBe(rejectedBefore.workbook);
    expect(s.snapshot().history).toEqual(rejectedBefore.history);
  } finally {s.dispose();}
});
