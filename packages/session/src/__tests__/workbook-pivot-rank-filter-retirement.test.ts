import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotFieldMenuReadModel, getWorkbookPivotFieldHeaderReadModels} from "../runtime";
async function fixture(labels = false) {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText(labels ? "Region\tUnits\tSales\nNorth\t2\t10\nNortheast\t3\t30\nSouth\t4\t100" : "Region\tUnits\tSales\nEast\t2\t20\nWest\t3\t30")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: labels ? 3 : 2, col: 2}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return s;
  } catch (error) {s.dispose(); throw error;}
}
it("preserves original Top N output, normalized counts, bounds and exact history", async () => {
  const s = await fixture(true);
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), region = initial.fields.find(field => field.name === "Region")!;
    const filter = () => getWorkbookPivotFieldMenuReadModel(s.snapshot(), initial.pivotId, region.id)!.filter;
    const header = () => getWorkbookPivotFieldHeaderReadModels(s.snapshot(), {start: {row: 0, col: 0}, end: {row: 19, col: 9}}).find(item => item.fieldIds.includes(region.id))!;
    const sales = filter().measures.find(measure => measure.label === "Sum of Sales")!;
    const labels = () => [1, 2, 3].map(row => s.snapshot().workbook.cell(initial.sheetId, {row, col: 0})?.value);
    expect(filter().rank).toMatchObject({direction: "top", count: "10"}); expect(header().filtered).toBe(false);
    expect(filter().target).toMatchObject({kind: "session.editPivotAxisFilter", fieldId: region.id});
    const clear = () => filter().clearCommands.find(option => option.filterKind === "rank")!.command!;
    expect(clear()).toMatchObject({edit: {kind: "clear", filterKind: "rank"}});
    const before = s.snapshot(), edit = {kind: "rank" as const, measureId: sales.id, direction: "top" as const, count: "2"};
    expect(await s.execute({...filter().target!, edit})).toMatchObject({status: "committed"});
    expect(read().report.definition.filters).toEqual([expect.objectContaining({kind: "rank", fieldId: region.id, measureId: sales.id, direction: "top", count: 2})]);
    expect(labels()).toEqual(["Northeast", "South", "Grand Total"]);
    expect(s.snapshot().workbook.cell(initial.sheetId, {row: 3, col: 2})?.value).toEqual({kind: "number", value: 130});
    expect(filter().rank).toEqual({measureId: sales.id, direction: "top", count: "2"}); expect(header().filtered).toBe(true);
    const filtered = s.snapshot(); expect(filtered.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(await s.execute({...filter().target!, edit: {...edit, count: "02"}})).toMatchObject({status: "unchanged"});
    expect(s.snapshot().history).toEqual(filtered.history);
    await s.undo(); expect(labels()).toEqual(["North", "Northeast", "South"]); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(filtered.workbook.document());
    const invalidBefore = s.snapshot();
    for (const invalid of [{...edit, count: "0"}, {...edit, count: "2.5"}, {...edit, count: "1001"}, {...edit, measureId: "missing"}]) {
      expect(await s.execute({...filter().target!, edit: invalid})).toMatchObject({status: "rejected", code: "invalidPivotAxisFilter"});
      expect(s.snapshot().workbook).toBe(invalidBefore.workbook); expect(s.snapshot().history).toEqual(invalidBefore.history);
    }
    expect(await s.execute(clear())).toMatchObject({status: "committed"});
    const cleared = s.snapshot(); expect(read().report.definition.filters).toEqual([]);
    expect(await s.execute(clear())).toMatchObject({status: "unchanged"}); expect(s.snapshot().history).toEqual(cleared.history);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(filtered.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(cleared.workbook.document());
    expect(await s.execute({...filter().target!, edit: {...edit, count: "1000"}})).toMatchObject({status: "committed"});
    expect(labels()).toEqual(["North", "Northeast", "South"]);
  } finally {s.dispose();}
});
it("preserves Bottom N across axes and prunes rank rules with their measure or axis", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), region = initial.fields.find(field => field.name === "Region")!;
    const filter = () => getWorkbookPivotFieldMenuReadModel(s.snapshot(), initial.pivotId, region.id)!.filter;
    const sales = filter().measures.find(measure => measure.label === "Sum of Sales")!;
    const before = s.snapshot();
    expect(await s.execute({...filter().target!, edit: {kind: "rank", measureId: sales.id, direction: "bottom", count: "1"}})).toMatchObject({status: "committed"});
    const filtered = s.snapshot();
    expect(s.snapshot().workbook.cell(initial.sheetId, {row: 1, col: 0})?.value).toBe("East");
    expect(await s.execute(read().areas.find(area => area.area === "rows")!.items[0].moveCommands.find(option => option.area === "columns")!.command!)).toMatchObject({status: "committed"});
    const columns = s.snapshot(); expect(filter().rank).toEqual({measureId: sales.id, direction: "bottom", count: "1"});
    expect(await s.execute(read().areas.find(area => area.area === "values")!.items.find(item => item.id === sales.id)!.removeCommand!)).toMatchObject({status: "committed"});
    const removed = s.snapshot(); expect(read().report.definition.filters).toEqual([]);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(columns.workbook.document());
    expect(filter().filters.some(rule => rule.kind === "rank")).toBe(true);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(removed.workbook.document());
    await s.undo();
    expect(await s.execute(read().areas.find(area => area.area === "columns")!.items[0].moveCommands.find(option => option.area === "filters")!.command!)).toMatchObject({status: "committed"});
    const moved = s.snapshot();
    expect(read().report.definition.filters).toEqual([expect.objectContaining({kind: "items", fieldId: region.id})]);
    expect(moved.history.undoDepth).toBe(before.history.undoDepth + 3);
    for (const expected of [columns, filtered, before]) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document());}
    for (const expected of [filtered, columns, moved]) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document());}
  } finally {s.dispose();}
});
