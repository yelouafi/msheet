import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookCellReadModel} from "../runtime";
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
it("seals generated-cell semantics and retains captured placement after a report move", async () => {
  const s = await fixture();
  try {
    const captured = s.snapshot(), workbook = captured.workbook, before = workbook.document();
    const report = workbook.pivotReports()[0], sheetId = report.sheetId;
    const range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
    const headers = workbook.pivotFieldHeaders(sheetId, range);
    const styles = workbook.pivotCellStyles(sheetId, range);
    const cell = before.results.pivots[report.id].layout.cells.find(cell => cell.role === "rowFieldHeader")!;
    const model = getWorkbookCellReadModel(captured, range.start);
    expect(report.anchor).toEqual({row: 0, col: 0});
    expect(cell).toMatchObject({role: "rowFieldHeader", fieldId: "field-1", offset: {row: 0, col: 0}});
    expect(headers).toMatchObject([{pivotId: report.id, fieldId: "field-1", label: "Region", row: 0, col: 0}]);
    expect(styles[0].pivotTableStyle.role).toBe("rowFieldHeader");
    expect(model).toMatchObject({anchor: {row: 0, col: 0}, cell: {value: "Region"}, pivotTableStyle: {role: "rowFieldHeader"}});
    // Published data are immutable instead of mutable defensive clones. Exercise
    // runtime writes as well as TypeScript's readonly declarations.
    for (const [object, key, value] of [
      [report.anchor, "row", 99], [cell.offset, "row", 99],
      [headers[0], "fieldId", "corrupted"], [headers[0].fieldIds, "0", "corrupted"],
      [styles[0].pivotTableStyle, "role", "value"], [model.bounds.topLeft, "row", 99],
      [model.cell!, "value", "corrupted"],
    ] as const) {
      expect(Object.isFrozen(object)).toBe(true);
      expect(Reflect.set(object, key, value)).toBe(false);
    }
    expect(workbook.pivotReports()[0]).toEqual(report);
    expect(workbook.pivotFieldHeaders(sheetId, range)).toEqual(headers);
    expect(workbook.pivotCellStyles(sheetId, range)).toEqual(styles);
    expect(getWorkbookCellReadModel(captured, range.start)).toEqual(model);
    expect(s.snapshot().workbook.document()).toEqual(before);
    expect(s.snapshot().history).toEqual(captured.history);
    expect(await s.execute({kind: "pivot.setPlacements", updates: [{pivotId: report.id, sheetId, anchor: {row: 5, col: 2}}]})).toMatchObject({status: "committed"});
    const moved = s.snapshot();
    expect(moved.workbook.pivotReports()[0].anchor).toEqual({row: 5, col: 2});
    expect(moved.workbook.pivotFieldHeaders(sheetId, range)).toEqual([]);
    expect(getWorkbookCellReadModel(moved, {row: 5, col: 2}).cell?.value).toBe("Region");
    expect(workbook.document()).toEqual(before);
    expect(workbook.pivotReports()[0]).toEqual(report);
    expect(workbook.pivotFieldHeaders(sheetId, range)).toEqual(headers);
    expect(getWorkbookCellReadModel(captured, range.start)).toEqual(model);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(moved.workbook.document());
  } finally {s.dispose();}
});
