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
it("filters original axis labels before aggregation and value sorting with exact history", async () => {
  const s = await fixture(true);
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), region = initial.fields.find(field => field.name === "Region")!, units = initial.fields.find(field => field.name === "Units")!;
    const menu = () => getWorkbookPivotFieldMenuReadModel(s.snapshot(), initial.pivotId, region.id)!;
    const header = () => getWorkbookPivotFieldHeaderReadModels(s.snapshot(), {start: {row: 0, col: 0}, end: {row: 19, col: 9}}).find(item => item.fieldIds.includes(region.id))!;
    const labels = () => [1, 2, 3].map(row => s.snapshot().workbook.cell(initial.sheetId, {row, col: 0})?.value);
    const before = s.snapshot();
    expect(menu().filter.label).toEqual({operator: "equals", value: ""}); expect(header().filtered).toBe(false);
    const edit = {kind: "label" as const, operator: "beginsWith" as const, value: " n "};
    expect(await s.execute({...menu().filter.target!, edit})).toMatchObject({status: "committed"});
    expect(read().report.definition.filters).toEqual([expect.objectContaining({kind: "label", fieldId: region.id, operator: "beginsWith", value: "n"})]);
    expect(labels()).toEqual(["North", "Northeast", "Grand Total"]);
    expect(s.snapshot().workbook.cell(initial.sheetId, {row: 3, col: 2})?.value).toEqual({kind: "number", value: 40});
    expect(read().areas.find(area => area.area === "filters")!.items).toEqual([]);
    expect(menu().filter.label).toEqual({operator: "beginsWith", value: "n"}); expect(header().filtered).toBe(true);
    const filtered = s.snapshot();
    expect(await s.execute({...menu().filter.target!, edit})).toMatchObject({status: "unchanged"});
    expect(s.snapshot().workbook.document()).toEqual(filtered.workbook.document()); expect(s.snapshot().history).toEqual(filtered.history);
    const sales = initial.measures.find(measure => measure.caption === "Sum of Sales")!;
    expect(await s.execute(menu().sort.options.find(option => option.kind === "valueDescending" && option.measure === sales.caption)!.command!)).toMatchObject({status: "committed"});
    const sorted = s.snapshot(); expect(labels()).toEqual(["Northeast", "North", "Grand Total"]);
    expect(menu().filter.label).toEqual({operator: "beginsWith", value: "n"});
    expect(menu().sort.selectedKey).toBe(JSON.stringify([sales.id, "descending"]));
    expect(header()).toMatchObject({filtered: true, sorted: true});
    expect(sorted.history.undoDepth).toBe(before.history.undoDepth + 2);
    await s.undo(); expect(labels()[0]).toBe("North"); expect(s.snapshot().workbook.document()).toEqual(filtered.workbook.document());
    await s.undo(); expect(labels()[2]).toBe("South"); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(sorted.workbook.document());
    const clear = () => menu().filter.clearCommands.find(option => option.filterKind === "label")!.command!;
    expect(await s.execute(clear())).toMatchObject({status: "committed"});
    const cleared = s.snapshot(); expect(read().report.definition.filters).toEqual([]); expect(labels()).toEqual(["South", "Northeast", "North"]);
    expect(await s.execute(clear())).toMatchObject({status: "unchanged"});
    expect(await s.execute({...menu().filter.target!, edit: {...edit, value: " "}})).toMatchObject({status: "rejected", code: "invalidPivotAxisFilter"});
    expect(await s.execute({...menu().filter.target!, fieldId: units.id, edit: {...edit, value: "2"}})).toMatchObject({status: "rejected", code: "invalidPivotAxisFilter"});
    expect(s.snapshot().workbook).toBe(cleared.workbook); expect(s.snapshot().history).toEqual(cleared.history);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(sorted.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(cleared.workbook.document());
  } finally {s.dispose();}
});
it("retains the original label filter between axes and prunes it on moving to report Filters", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), region = initial.fields.find(field => field.name === "Region")!;
    const menu = () => getWorkbookPivotFieldMenuReadModel(s.snapshot(), initial.pivotId, region.id)!;
    const before = s.snapshot();
    expect(await s.execute({...menu().filter.target!, edit: {kind: "label", operator: "equals", value: "East"}})).toMatchObject({status: "committed"});
    const filtered = s.snapshot();
    expect(await s.execute(read().areas.find(area => area.area === "rows")!.items[0].moveCommands.find(option => option.area === "columns")!.command!)).toMatchObject({status: "committed"});
    const columns = s.snapshot();
    expect(menu().filter.label).toEqual({operator: "equals", value: "East"});
    expect(read().report.definition.filters).toEqual([expect.objectContaining({kind: "label", fieldId: region.id, operator: "equals", value: "East"})]);
    expect(await s.execute(read().areas.find(area => area.area === "columns")!.items[0].moveCommands.find(option => option.area === "filters")!.command!)).toMatchObject({status: "committed"});
    const moved = s.snapshot();
    expect(read().report.definition.filters).toEqual([expect.objectContaining({kind: "items", fieldId: region.id})]);
    expect(read().areas.find(area => area.area === "columns")!.items).toEqual([]);
    expect(read().areas.find(area => area.area === "filters")!.items).toHaveLength(1);
    expect(moved.history.undoDepth).toBe(before.history.undoDepth + 3);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(columns.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(filtered.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(moved.workbook.document());
  } finally {s.dispose();}
});
