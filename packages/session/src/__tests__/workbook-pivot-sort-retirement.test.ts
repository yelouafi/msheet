import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotAxisPresentationReadModel} from "../runtime";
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
it("preserves original label/value sorting, no-ops, invalid targets and exact history", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), region = initial.fields.find(field => field.name === "Region")!, units = initial.fields.find(field => field.name === "Units")!;
    const sales = initial.measures.find(measure => measure.caption === "Sum of Sales")!;
    const sort = () => getWorkbookPivotAxisPresentationReadModel(s.snapshot(), initial.pivotId, region.id)!.sort;
    const command = (kind: string, measure = "") => sort().options.find(option => option.kind === kind && option.measure === measure)!.command!;
    const labels = () => [1, 2].map(row => s.snapshot().workbook.cell(initial.sheetId, {row, col: 0})?.value);
    expect(sort().selectedKey).toBe("source");
    expect(sort().options.map(option => [option.kind, option.measure])).toEqual([
      ["source", ""], ["labelAscending", ""], ["labelDescending", ""],
      ["valueAscending", "Sum of Units"], ["valueDescending", "Sum of Units"],
      ["valueAscending", "Sum of Sales"], ["valueDescending", "Sum of Sales"],
    ]);
    expect(command("valueDescending", "Sum of Sales")).toMatchObject({edit: {kind: "sort", rule: {direction: "descending", by: {kind: "value", measureId: sales.id}}}});
    const before = s.snapshot(), descending = command("labelDescending");
    expect(await s.execute(descending)).toMatchObject({status: "committed"});
    expect(read().report.definition.sort).toEqual([{fieldId: region.id, direction: "descending", by: {kind: "label"}}]);
    expect(labels()).toEqual(["West", "East"]); expect(sort().selectedKey).toBe("label:descending");
    const afterLabel = s.snapshot(); expect(afterLabel.history.undoDepth).toBe(2);
    expect(await s.execute(command("labelDescending"))).toMatchObject({status: "unchanged"});
    expect(s.snapshot().workbook.document()).toEqual(afterLabel.workbook.document()); expect(s.snapshot().history).toEqual(afterLabel.history);
    expect(await s.execute(descending)).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(await s.execute(command("valueAscending", "Sum of Sales"))).toMatchObject({status: "committed"});
    expect(read().report.definition.sort).toEqual([{fieldId: region.id, direction: "ascending", by: {kind: "value", measureId: sales.id}}]);
    expect(labels()).toEqual(["East", "West"]); expect(sort().selectedKey).toBe(JSON.stringify([sales.id, "ascending"]));
    const afterValue = s.snapshot(); expect(afterValue.history.undoDepth).toBe(3);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(afterLabel.workbook.document()); expect(labels()).toEqual(["West", "East"]);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(afterValue.workbook.document());
    expect(await s.execute(command("source"))).toMatchObject({status: "committed"});
    expect(read().report.definition.sort).toEqual([]); expect(labels()).toEqual(["East", "West"]);
    const reset = s.snapshot(), target = command("labelAscending");
    if (target.kind !== "session.editPivotAxisPresentation") throw Error("Expected axis presentation command");
    expect(await s.execute({...target, fieldId: units.id})).toMatchObject({status: "rejected", code: "invalidPivotAxisPresentation"});
    expect(await s.execute({...target, edit: {kind: "sort", rule: {direction: "descending", by: {kind: "value", measureId: "missing"}}}})).toMatchObject({status: "rejected", code: "invalidPivotAxisPresentation"});
    expect(s.snapshot().workbook).toBe(reset.workbook); expect(s.snapshot().history).toEqual(reset.history);
    for (let index = 0; index < 3; index++) await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    for (let index = 0; index < 3; index++) await s.redo(); expect(s.snapshot().workbook.document()).toEqual(reset.workbook.document());
  } finally {s.dispose();}
});
it("prunes original sort references when their measure or axis is removed and restores them exactly", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), region = initial.fields.find(field => field.name === "Region")!;
    const sort = () => getWorkbookPivotAxisPresentationReadModel(s.snapshot(), initial.pivotId, region.id)!.sort;
    expect(await s.execute(sort().options.find(option => option.kind === "valueDescending" && option.measure === "Sum of Sales")!.command!)).toMatchObject({status: "committed"});
    const sorted = s.snapshot();
    expect(await s.execute(read().areas.find(area => area.area === "values")!.items.find(item => item.name === "Sum of Sales")!.removeCommand!)).toMatchObject({status: "committed"});
    const removed = s.snapshot(); expect(read().report.definition.sort).toEqual([]);
    expect(removed.history.undoDepth).toBe(sorted.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(sorted.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(removed.workbook.document());
    expect(await s.execute(sort().options.find(option => option.kind === "labelAscending")!.command!)).toMatchObject({status: "committed"});
    const labelSorted = s.snapshot();
    expect(await s.execute(read().areas.find(area => area.area === "rows")!.items[0].moveCommands.find(option => option.area === "filters")!.command!)).toMatchObject({status: "committed"});
    const moved = s.snapshot(); expect(read().report.definition.sort).toEqual([]);
    expect(read().report.definition.rowFieldIds).toEqual([]); expect(read().report.definition.filters).toMatchObject([{fieldId: region.id}]);
    expect(moved.history.undoDepth).toBe(labelSorted.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(labelSorted.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(moved.workbook.document());
  } finally {s.dispose();}
});
