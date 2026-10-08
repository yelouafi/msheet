import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotReportFilterHeaders, getWorkbookPivotReportFilterMenu} from "../runtime";
const sourceReads = vi.hoisted(() => vi.fn());
vi.mock("../../../workbook-runtime/src/features/pivot-source", async importOriginal => {
  const actual = await importOriginal<typeof import("../../../workbook-runtime/src/features/pivot-source")>();
  return {...actual, preparePivotSource: (...args: Parameters<typeof actual.preparePivotSource>) => {sourceReads(); return actual.preparePivotSource(...args);}};
});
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
it("keeps original grid filter labels on the retained schema until explicit refresh", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), region = initial.fields.find(field => field.name === "Region")!;
    expect(await s.execute(region.addCommands.find(option => option.area === "filters")!.command!)).toMatchObject({status: "committed"});
    const filterId = read().areas.find(area => area.area === "filters")!.items[0].id;
    const headers = () => getWorkbookPivotReportFilterHeaders(s.snapshot(), {start: {row: 0, col: 0}, end: {row: 19, col: 9}});
    const menu = () => getWorkbookPivotReportFilterMenu(s.snapshot(), initial.pivotId, filterId)!;
    const check = (name: string) => {
      sourceReads.mockClear();
      expect(read().areas.find(area => area.area === "filters")!.items[0].name).toBe(name);
      expect(headers()[0]).toMatchObject({pivotId: initial.pivotId, filterId, fieldId: region.id, label: name});
      expect(menu().fieldName).toBe(name);
      expect(menu().members.map(member => member.label)).toEqual(["East", "West"]);
      expect(sourceReads).not.toHaveBeenCalled();
    };
    check("Region");
    const before = s.snapshot();
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Area"}]})).toMatchObject({status: "committed"});
    const renamed = s.snapshot(); check("Region");
    expect(renamed.workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("Area");
    sourceReads.mockClear();
    expect(await s.execute(read().refreshCommand!)).toMatchObject({status: "committed"});
    expect(sourceReads).toHaveBeenCalled();
    const refreshed = s.snapshot(); check("Area");
    expect(refreshed.history.undoDepth).toBe(renamed.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(renamed.workbook.document()); check("Region");
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); check("Region");
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(refreshed.workbook.document()); check("Area");
  } finally {s.dispose();}
});
