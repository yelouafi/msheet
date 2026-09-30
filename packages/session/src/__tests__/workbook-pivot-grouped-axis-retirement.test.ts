import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotNumericGroupingReadModel, getWorkbookPivotAxisPresentationReadModel, getWorkbookPivotAxisFilterReadModel} from "../runtime";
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
it("preserves all original grouped-axis features when removing an unrelated axis", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), units = initial.fields.find(field => field.name === "Units")!, region = initial.fields.find(field => field.name === "Region")!;
    expect(await s.execute(units.addCommands.find(option => option.area === "rows")!.command!)).toMatchObject({status: "committed"});
    expect(await s.execute({...getWorkbookPivotNumericGroupingReadModel(s.snapshot(), initial.pivotId, units.id)!.target!, edit: {kind: "numeric", start: "0", end: "5", step: "1"}})).toMatchObject({status: "committed"});
    const groupedId = `${units.id}:numeric-group`;
    const presentation = () => getWorkbookPivotAxisPresentationReadModel(s.snapshot(), initial.pivotId, groupedId)!;
    const filter = () => getWorkbookPivotAxisFilterReadModel(s.snapshot(), initial.pivotId, groupedId)!;
    expect(await s.execute(presentation().sort.options.find(option => option.kind === "labelDescending")!.command!)).toMatchObject({status: "committed"});
    expect(await s.execute(presentation().subtotal.options.find(option => option.mode === "automatic")!.command!)).toMatchObject({status: "committed"});
    expect(await s.execute(presentation().showItemsWithNoData.command!)).toMatchObject({status: "committed"});
    expect(await s.execute({...filter().target!, edit: {kind: "label", operator: "contains", value: "2"}})).toMatchObject({status: "committed"});
    const salesId = read().measures.find(measure => measure.caption === "Sum of Sales")!.id;
    expect(await s.execute({...read().measures.find(measure => measure.id === salesId)!.target!, patch: {valueCalculation: {kind: "runningTotal", baseFieldId: groupedId}}})).toMatchObject({status: "committed"});
    const before = s.snapshot(), definition = read().report.definition;
    expect(await s.execute(read().areas.find(area => area.area === "rows")!.items.find(item => item.fieldId === region.id)!.removeCommand!)).toMatchObject({status: "committed"});
    const after = s.snapshot(), result = read().report.definition;
    expect(result.rowFieldIds).toEqual([units.id]);
    expect(result.numericGroupings).toEqual(definition.numericGroupings); expect(result.numericGroupings).toHaveLength(1);
    expect(result.sort).toEqual([{fieldId: groupedId, direction: "descending", by: {kind: "label"}}]);
    expect(result.subtotals).toEqual([{fieldId: groupedId, mode: "automatic"}]);
    expect(result.showItemsWithNoDataFieldIds).toEqual([groupedId]);
    expect(result.filters).toEqual(definition.filters);
    expect(result.filters).toMatchObject([{fieldId: groupedId, kind: "label", operator: "contains", value: "2"}]);
    expect(result.measures.find(measure => measure.id === salesId)?.valueCalculation).toEqual({kind: "runningTotal", baseFieldId: groupedId});
    expect(presentation()).toMatchObject({sort: {selectedKey: "label:descending"}, subtotal: {mode: "automatic"}, showItemsWithNoData: {checked: true}});
    expect(filter().label).toEqual({operator: "contains", value: "2"});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {s.dispose();}
});
