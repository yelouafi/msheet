import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
const reads = vi.hoisted(() => ({source: vi.fn(), details: vi.fn()}));
// Observe real materialization separately from the cheap eligibility query.
vi.mock("../../../workbook-runtime/src/read-pivot-details", async importOriginal => {
  const actual = await importOriginal<typeof import("../../../workbook-runtime/src/read-pivot-details")>();
  return {...actual, readPivotDetails: (...args: Parameters<typeof actual.readPivotDetails>) => {
    if (!args[5]) reads.details();
    return actual.readPivotDetails(...args);
  }};
});
vi.mock("../../../workbook-runtime/src/read-pivot-source", async importOriginal => {
  const actual = await importOriginal<typeof import("../../../workbook-runtime/src/read-pivot-source")>();
  return {...actual, readPivotSource: (...args: Parameters<typeof actual.readPivotSource>) => {reads.source(); return actual.readPivotSource(...args);}};
});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotDetailsReadModel} from "../runtime";
async function fixture() {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText("Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return s;
  } catch (error) {s.dispose(); throw error;}
}
it("builds the original sales field list from retained source data", async () => {
  const s = await fixture();
  try {
    reads.source.mockClear();
    expect(getWorkbookPivotEditorReadModel(s.snapshot())).toMatchObject({fields: [{name: "Region", kind: "text"}, {name: "Units", kind: "number"}, {name: "Sales", kind: "number"}]});
    expect(reads.source).not.toHaveBeenCalled();
  } finally {s.dispose();}
});
it("extracts the original sales records only on Show Details and restores the worksheet through history", async () => {
  const s = await fixture();
  try {
    const pivotSheetId = s.snapshot().activeSheetId;
    s.selectCell(pivotSheetId, {row: 3, col: 2}); await s.clearHistory();
    reads.details.mockClear(); const before = s.snapshot(), model = getWorkbookPivotDetailsReadModel(before);
    expect(model).toMatchObject({enabled: true, command: {kind: "session.showPivotDetails", sheetId: pivotSheetId, cell: {row: 3, col: 2}}});
    expect(reads.details).not.toHaveBeenCalled();
    if (!model.command) throw Error("Expected Show Details command");
    expect(await s.execute(model.command)).toMatchObject({status: "committed"}); expect(reads.details).toHaveBeenCalledOnce();
    const after = s.snapshot(), detailSheetId = after.activeSheetId;
    expect(detailSheetId).not.toBe(pivotSheetId); expect(after.selection.activeCell).toEqual({row: 0, col: 0});
    const values = [0, 1, 2].map(row => [0, 1, 2].map(col => after.workbook.cell(detailSheetId, {row, col})?.value));
    expect(values).toEqual([["Region", "Units", "Sales"], ["East", {kind: "number", value: 2}, {kind: "number", value: 20}], ["West", {kind: "number", value: 3}, {kind: "number", value: 30}]]);
    expect(after.workbook.document().sheets[detailSheetId].cells).toHaveLength(9);
    expect(after.workbook.cell(detailSheetId, {row: 0, col: 0})?.format).toEqual({bold: true});
    expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().workbook.sheets.some(sheet => sheet.id === detailSheetId)).toBe(false);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().workbook.cell(detailSheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 30});
  } finally {s.dispose();}
});
