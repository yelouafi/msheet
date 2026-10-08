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
it("preserves original aggregated value filtering, composition, invalid inputs and exact history", async () => {
  const s = await fixture(true);
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), region = initial.fields.find(field => field.name === "Region")!;
    const filter = () => getWorkbookPivotFieldMenuReadModel(s.snapshot(), initial.pivotId, region.id)!.filter;
    const header = () => getWorkbookPivotFieldHeaderReadModels(s.snapshot(), {start: {row: 0, col: 0}, end: {row: 19, col: 9}}).find(item => item.fieldIds.includes(region.id))!;
    const sales = filter().measures.find(measure => measure.label === "Sum of Sales")!;
    const labels = () => [1, 2, 3].map(row => s.snapshot().workbook.cell(initial.sheetId, {row, col: 0})?.value);
    expect(filter().value).toMatchObject({operator: "greaterThan", value: "", secondValue: ""});
    expect(filter().target).toMatchObject({kind: "session.editPivotAxisFilter", fieldId: region.id});
    expect(filter().clearCommands.find(option => option.filterKind === "value")!.command).toMatchObject({edit: {kind: "clear", filterKind: "value"}});
    const before = s.snapshot(), edit = {kind: "value" as const, measureId: sales.id, operator: "greaterThan" as const, value: "25"};
    expect(await s.execute({...filter().target!, edit})).toMatchObject({status: "committed"});
    expect(read().report.definition.filters).toEqual([expect.objectContaining({kind: "value", fieldId: region.id, measureId: sales.id, operator: "greaterThan", value: {kind: "number", value: 25}})]);
    expect(labels()).toEqual(["Northeast", "South", "Grand Total"]);
    expect(s.snapshot().workbook.cell(initial.sheetId, {row: 3, col: 2})?.value).toEqual({kind: "number", value: 130});
    expect(filter().value).toMatchObject({measureId: sales.id, operator: "greaterThan", value: "25"}); expect(header().filtered).toBe(true);
    const filtered = s.snapshot(); expect(filtered.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(await s.execute({...filter().target!, edit: {...edit, value: "25.0"}})).toMatchObject({status: "unchanged"});
    expect(s.snapshot().history).toEqual(filtered.history); expect(s.snapshot().workbook.document()).toEqual(filtered.workbook.document());
    await s.undo(); expect(labels()).toEqual(["North", "Northeast", "South"]); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(filtered.workbook.document());
    expect(await s.execute({...filter().target!, edit: {kind: "label", operator: "contains", value: "th"}})).toMatchObject({status: "committed"});
    const combined = s.snapshot();
    expect(filter().filters.map(rule => rule.kind).sort()).toEqual(["label", "value"]); expect(header().filtered).toBe(true);
    expect(filter().label).toEqual({operator: "contains", value: "th"}); expect(filter().value).toMatchObject({measureId: sales.id, value: "25"});
    expect(await s.execute(filter().clearCommands.find(option => option.filterKind === "all")!.command!)).toMatchObject({status: "committed"});
    const cleared = s.snapshot(); expect(read().report.definition.filters).toEqual([]); expect(header().filtered).toBe(false);
    expect(labels()).toEqual(["North", "Northeast", "South"]);
    for (const invalid of [{...edit, value: "not a number"}, {...edit, measureId: "missing"}, {...edit, operator: "between" as const, value: "100", secondValue: "25"}]) {
      expect(await s.execute({...filter().target!, edit: invalid})).toMatchObject({status: "rejected", code: "invalidPivotAxisFilter"});
      expect(s.snapshot().workbook).toBe(cleared.workbook); expect(s.snapshot().history).toEqual(cleared.history);
    }
    expect(cleared.history.undoDepth).toBe(before.history.undoDepth + 3);
    for (const expected of [combined, filtered, before]) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document());}
    for (const expected of [filtered, combined, cleared]) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document());}
  } finally {s.dispose();}
});
it("retains the original value filter across axes and prunes it when its measure is removed", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), region = initial.fields.find(field => field.name === "Region")!;
    const filter = () => getWorkbookPivotFieldMenuReadModel(s.snapshot(), initial.pivotId, region.id)!.filter;
    const sales = filter().measures.find(measure => measure.label === "Sum of Sales")!;
    const before = s.snapshot();
    expect(await s.execute({...filter().target!, edit: {kind: "value", measureId: sales.id, operator: "greaterThanOrEqual", value: "20"}})).toMatchObject({status: "committed"});
    const filtered = s.snapshot();
    expect(await s.execute(read().areas.find(area => area.area === "rows")!.items[0].moveCommands.find(option => option.area === "columns")!.command!)).toMatchObject({status: "committed"});
    const columns = s.snapshot();
    expect(filter().value).toMatchObject({measureId: sales.id, operator: "greaterThanOrEqual", value: "20"});
    expect(filter().filters).toEqual([expect.objectContaining({kind: "value", fieldId: region.id, measureId: sales.id})]);
    expect(await s.execute(read().areas.find(area => area.area === "values")!.items.find(item => item.id === sales.id)!.removeCommand!)).toMatchObject({status: "committed"});
    const removed = s.snapshot(); expect(read().report.definition.filters).toEqual([]);
    expect(read().measures.some(measure => measure.id === sales.id)).toBe(false);
    expect(removed.history.undoDepth).toBe(before.history.undoDepth + 3);
    for (const expected of [columns, filtered, before]) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document());}
    for (const expected of [filtered, columns, removed]) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document());}
  } finally {s.dispose();}
});
