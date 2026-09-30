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
it("places original added and moved fields at index zero in one exact history step", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), sales = initial.fields.find(field => field.name === "Sales")!, region = initial.fields.find(field => field.name === "Region")!;
    const add = () => read().fields.find(field => field.id === sales.id)!.addCommands.find(option => option.area === "values")!.command!;
    const before = s.snapshot(), command = add();
    if (command.kind !== "session.editPivotField" || command.edit.kind !== "add") throw Error("Expected add command");
    expect(await s.execute({...command, edit: {...command.edit, toIndex: 0}})).toMatchObject({status: "committed"});
    const added = s.snapshot(), extra = read().measures[0];
    expect(initial.measures.map(measure => measure.id)).not.toContain(extra.id);
    expect(read().measures.map(measure => [measure.id, measure.sourceFieldId])).toEqual([[extra.id, sales.id], ...initial.measures.map(measure => [measure.id, measure.sourceFieldId])]);
    expect(added.history.undoDepth).toBe(2);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(added.workbook.document());
    await s.undo();
    const move = read().areas.find(area => area.area === "values")!.items.find(item => item.fieldId === sales.id)!.moveCommands.find(option => option.area === "rows")!.command!;
    if (move.kind !== "session.editPivotField" || move.edit.kind !== "move") throw Error("Expected move command");
    expect(await s.execute({...move, edit: {...move.edit, toIndex: 0}})).toMatchObject({status: "committed"});
    const moved = s.snapshot();
    expect(read().report.definition).toMatchObject({rowFieldIds: [sales.id, region.id], measures: [{id: initial.measures[0].id}]});
    expect(read().measures).toHaveLength(1); expect(moved.history.undoDepth).toBe(2);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(moved.workbook.document());
    await s.undo();
    const invalidBefore = s.snapshot(), fresh = add();
    if (fresh.kind !== "session.editPivotField" || fresh.edit.kind !== "add") throw Error("Expected add command");
    expect(await s.execute({...fresh, edit: {...fresh.edit, toIndex: -1}})).toMatchObject({status: "rejected", code: "invalidPivotField"});
    expect(s.snapshot().workbook).toBe(invalidBefore.workbook); expect(s.snapshot().history).toEqual(invalidBefore.history);
  } finally {s.dispose();}
});
it("keeps original repeated Sales instances independent through settings, count, refresh and history", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), sales = initial.fields.find(field => field.name === "Sales")!;
    const states = [s.snapshot().workbook.document()];
    const value = (col: number, row = 1) => s.snapshot().workbook.cell(initial.sheetId, {row, col})?.value;
    expect(await s.execute(sales.addCommands.find(option => option.area === "values")!.command!)).toMatchObject({status: "committed"});
    const duplicateId = read().measures[2].id;
    expect(new Set(read().measures.map(measure => measure.id)).size).toBe(3);
    expect(read().measures).toMatchObject([{id: initial.measures[0].id, caption: "Sum of Units"}, {id: initial.measures[1].id, sourceFieldId: sales.id, caption: "Sum of Sales", summarizeBy: "sum"}, {id: duplicateId, sourceFieldId: sales.id, caption: "Sum of Sales2", summarizeBy: "sum"}]);
    expect([value(2, 0), value(3, 0)]).toEqual(["Sum of Sales", "Sum of Sales2"]);
    expect([value(2), value(3)]).toEqual([{kind: "number", value: 20}, {kind: "number", value: 20}]);
    states.push(s.snapshot().workbook.document());
    const duplicate = () => read().measures.find(measure => measure.id === duplicateId)!;
    const invalidBefore = s.snapshot();
    expect(await s.execute({...duplicate().target!, patch: {caption: "sum of sales"}})).toMatchObject({status: "rejected"});
    expect(s.snapshot().workbook).toBe(invalidBefore.workbook); expect(s.snapshot().history).toEqual(invalidBefore.history);
    expect(await s.execute({...duplicate().target!, patch: {caption: "Sales Copy", displayFormat: "0.00"}})).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(await s.execute(duplicate().aggregations.find(option => option.summarizeBy === "count")!.command!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().measures[1]).toMatchObject({id: initial.measures[1].id, caption: "Sum of Sales", summarizeBy: "sum"});
    expect(read().measures[1]).not.toHaveProperty("displayFormat");
    expect(duplicate()).toMatchObject({id: duplicateId, caption: "Sales Copy", summarizeBy: "count", displayFormat: "0.00"});
    expect([value(2), value(3)]).toEqual([{kind: "number", value: 20}, {kind: "number", value: 1}]);
    expect(await s.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "40"}]})).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(await s.execute(read().refreshCommand!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().measures.map(measure => measure.id)).toEqual([...initial.measures.map(measure => measure.id), duplicateId]);
    expect([value(2), value(3)]).toEqual([{kind: "number", value: 40}, {kind: "number", value: 1}]);
    expect(s.snapshot().history.undoDepth).toBe(6);
    for (let index = states.length - 2; index >= 0; index--) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(states[index]);}
    for (let index = 1; index < states.length; index++) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(states[index]);}
  } finally {s.dispose();}
});
