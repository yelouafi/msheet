import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotMemberReadModels} from "../runtime";
async function fixture(axis: "row" | "column") {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText(axis === "row" ? "Region\tCity\tSales\nEast\tBoston\t20\nEast\tCambridge\t10\nWest\tMiami\t30" : "Region\tYear\tQuarter\tSales\nEast\tFY25\tQ1\t20\nEast\tFY25\tQ2\t10\nWest\tFY25\tQ1\t5\nWest\tFY26\tQ1\t7")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: axis === "row" ? 3 : 4, col: axis === "row" ? 2 : 3}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    if (axis === "column") for (const name of ["Year", "Quarter"]) {
      const model = getWorkbookPivotEditorReadModel(s.snapshot())!;
      const field = model.fields.find(field => field.name === name)!;
      const item = model.areas.find(area => area.area === "rows")!.items.find(item => item.fieldId === field.id)!;
      expect(await s.execute(item.moveCommands.find(option => option.area === "columns")!.command!)).toMatchObject({status: "committed"});
    }
    return s;
  } catch (error) {s.dispose(); throw error;}
}
it.each(["row", "column"] as const)("preserves original %s hierarchy output, stable refreshed members and collision rejection", async axis => {
  const s = await fixture(axis);
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), id = initial.pivotId, sheetId = initial.sheetId;
    const result = () => s.snapshot().workbook.document().results.pivots[id];
    const controls = () => getWorkbookPivotMemberReadModels(s.snapshot(), {start: {row: 0, col: 0}, end: {row: 19, col: 9}});
    const key = axis === "row" ? "collapsedRowMemberIds" : "collapsedColumnMemberIds";
    const tree = axis === "row" ? "rowTree" : "columnTree";
    const memberId = result().result[tree][0].id;
    const expandedSize = axis === "row" ? {width: 3, height: 5} : {width: 5, height: 6};
    const collapsedSize = axis === "row" ? {width: 3, height: 4} : {width: 4, height: 6};
    const value = (row: number, col: number) => s.snapshot().workbook.cell(sheetId, {row, col})?.value ?? null;
    const member = () => controls().find(control => control.memberId === memberId)!;
    const total = () => axis === "row" ? value(1, 2) : value(3, 1);
    expect(memberId).toBeTruthy();
    expect(result().layout).toMatchObject(expandedSize);
    expect(member()).toMatchObject({axis, label: axis === "row" ? "East" : "FY25", expanded: true,
      command: {kind: "session.setPivotMemberExpanded", axis, memberId, expanded: false}});
    const before = s.snapshot().workbook.document(), collapse = member().command;
    expect(await s.execute(collapse)).toMatchObject({status: "committed"});
    expect(read().report.definition[key]).toEqual([memberId]);
    expect(result().layout).toMatchObject(collapsedSize);
    if (axis === "row") {
      expect(value(1, 0)).toBe("East"); expect(value(1, 1)).toBeNull(); expect(value(2, 0)).toBe("West");
    } else {
      expect(value(0, 1)).toBe("FY25"); expect(value(1, 1)).toBeNull(); expect(value(3, 0)).toBe("East");
    }
    expect(total()).toEqual({kind: "number", value: 30});
    expect(member()).toMatchObject({axis, expanded: false, command: {kind: "session.setPivotMemberExpanded", memberId, expanded: true}});
    const after = s.snapshot();
    expect(await s.execute({...member().command, expanded: false})).toMatchObject({status: "unchanged"});
    expect(s.snapshot().history).toEqual(after.history);
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(await s.execute(collapse)).toMatchObject({status: "rejected", code: "staleRevision"});
    await s.undo();
    expect(result().layout).toMatchObject(expandedSize);
    expect(axis === "row" ? value(2, 1) : value(1, 1)).toBe(axis === "row" ? "Cambridge" : "Q1");
    expect(s.snapshot().workbook.document()).toEqual(before);
    await s.redo();
    expect(result().layout).toMatchObject(collapsedSize);
    expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: axis === "row" ? 2 : 3, input: "25"}]})).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "pivot.refresh", pivotIds: [id]})).toMatchObject({status: "committed"});
    expect(result().result[tree][0].id).toBe(memberId);
    expect(total()).toEqual({kind: "number", value: 35});
    expect(read().report.definition[key]).toEqual([memberId]);
    const blocker = axis === "row" ? {row: 4, col: 0} : {row: 0, col: 4};
    expect(await s.execute({kind: "cells.write", sheetId, writes: [{...blocker, input: "Blocker"}]})).toMatchObject({status: "committed"});
    const blocked = s.snapshot();
    expect(await s.execute(member().command)).toMatchObject({status: "rejected"});
    expect(s.snapshot().workbook).toBe(blocked.workbook);
    expect(s.snapshot().history).toEqual(blocked.history);
    expect(read().report.definition[key]).toEqual([memberId]);
    expect(await s.execute({kind: "cells.write", sheetId, writes: [{...blocker, input: ""}]})).toMatchObject({status: "committed"});
    expect(await s.execute(member().command)).toMatchObject({status: "committed"});
    expect(result().layout).toMatchObject(expandedSize);
    expect(read().report.definition[key]).toEqual([]);
    const invalidBefore = s.snapshot();
    expect(await s.execute({...member().command, memberId: "missing-member", expanded: false})).toMatchObject({status: "rejected", code: "invalidPivotMember"});
    if (axis === "column") expect(await s.execute({...member().command, axis: "row", expanded: false})).toMatchObject({status: "rejected", code: "invalidPivotMember"});
    expect(s.snapshot().workbook).toBe(invalidBefore.workbook);
    expect(s.snapshot().history).toEqual(invalidBefore.history);
  } finally {s.dispose();}
});
