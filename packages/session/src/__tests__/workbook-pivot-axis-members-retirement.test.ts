import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotFieldMenuReadModel, getWorkbookPivotFieldHeaderReadModels} from "../runtime";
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
it("preserves original axis member selection across Rows and Columns without adding a report filter", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), region = initial.fields.find(field => field.name === "Region")!;
    const filter = () => getWorkbookPivotFieldMenuReadModel(s.snapshot(), initial.pivotId, region.id)!.filter;
    const header = () => getWorkbookPivotFieldHeaderReadModels(s.snapshot(), {start: {row: 0, col: 0}, end: {row: 19, col: 9}}).find(header => header.fieldIds.includes(region.id))!;
    const area = (name: "rows" | "columns" | "filters") => read().areas.find(area => area.area === name)!.items;
    expect(header().filtered).toBe(false);
    expect(filter().members.map(({label, count, selected}) => ({label, count, selected}))).toEqual([
      {label: "East", count: 1, selected: true}, {label: "West", count: 1, selected: true}]);
    expect(filter().target).toMatchObject({kind: "session.editPivotAxisFilter", fieldId: region.id});
    expect(filter().clearCommands.find(option => option.filterKind === "axisItems")!.command).toMatchObject({fieldId: region.id, edit: {kind: "clear", filterKind: "axisItems"}});
    const west = filter().members.findIndex(member => member.label === "West"), westKey = filter().members[west].key;
    const before = s.snapshot(), command = {...filter().target!, edit: {kind: "members" as const, memberIndices: [west]}};
    expect(await s.execute(command)).toMatchObject({status: "committed"});
    const filtered = s.snapshot();
    expect(read().report.definition.filters).toEqual([expect.objectContaining({kind: "axisItems", fieldId: region.id, mode: "include", items: ["West"]})]);
    expect(area("filters")).toEqual([]);
    expect(filter().members.filter(member => member.selected).map(member => member.key)).toEqual([westKey]);
    expect(header().filtered).toBe(true);
    const value = (row: number) => s.snapshot().workbook.cell(initial.sheetId, {row, col: 0})?.value;
    expect(value(1)).toBe("West"); expect(value(2)).toBe("Grand Total");
    expect(filtered.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(await s.execute({...filter().target!, edit: command.edit})).toMatchObject({status: "unchanged"});
    expect(s.snapshot().history).toEqual(filtered.history); expect(s.snapshot().workbook.document()).toEqual(filtered.workbook.document());
    expect(await s.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
    await s.undo(); expect(value(1)).toBe("East"); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(value(1)).toBe("West"); expect(s.snapshot().workbook.document()).toEqual(filtered.workbook.document());
    expect(header().filtered).toBe(true); expect(filter().members.filter(member => member.selected).map(member => member.key)).toEqual([westKey]);
    expect(await s.execute(area("rows")[0].moveCommands.find(option => option.area === "columns")!.command!)).toMatchObject({status: "committed"});
    const columns = s.snapshot();
    expect(read().report.definition.filters).toEqual([expect.objectContaining({kind: "axisItems", fieldId: region.id, items: ["West"]})]);
    expect(header().filtered).toBe(true); expect(filter().members.filter(member => member.selected).map(member => member.key)).toEqual([westKey]);
    expect(area("filters")).toEqual([]);
    expect(await s.execute(area("columns")[0].moveCommands.find(option => option.area === "filters")!.command!)).toMatchObject({status: "committed"});
    const reportFilter = s.snapshot();
    expect(read().report.definition.filters).toEqual([expect.objectContaining({kind: "items", fieldId: region.id})]);
    expect(area("filters")).toHaveLength(1); expect(area("columns")).toEqual([]);
    expect(reportFilter.history.undoDepth).toBe(before.history.undoDepth + 3);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(columns.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(filtered.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(reportFilter.workbook.document());
  } finally {s.dispose();}
});
