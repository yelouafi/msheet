import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import type {WorkbookSessionCommand} from "../runtime";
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
it("preserves the original move, reorder, aggregate, filter and removal sequence with exact history", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const area = (name: "rows" | "columns" | "values" | "filters") => read().areas.find(area => area.area === name)!.items;
    const initial = read(), before = s.snapshot();
    const region = initial.fields.find(field => field.name === "Region")!;
    const sales = initial.fields.find(field => field.name === "Sales")!;
    const units = initial.fields.find(field => field.name === "Units")!;
    expect(area("rows").map(item => item.fieldId)).toEqual([region.id]);
    expect(area("values").map(item => item.fieldId)).toEqual([units.id, sales.id]);
    expect(region.addCommands.filter(option => option.command).map(option => option.area)).toEqual(["filters", "values"]);
    const documents = [before.workbook.document()];
    const run = async (command: WorkbookSessionCommand) => {
      const previous = s.snapshot();
      expect(await s.execute(command)).toMatchObject({status: "committed"});
      const after = s.snapshot();
      expect(after.history.undoDepth).toBe(previous.history.undoDepth + 1);
      documents.push(after.workbook.document());
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(previous.workbook.document());
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document());
    };
    await run(area("rows")[0].moveCommands.find(option => option.area === "columns")!.command!);
    expect(read().report.definition).toMatchObject({rowFieldIds: [], columnFieldIds: [region.id]});
    await run(area("values").find(item => item.fieldId === sales.id)!.moveEarlierCommand!);
    expect(read().report.definition.measures.map(measure => measure.sourceFieldId)).toEqual([sales.id, units.id]);
    const salesMeasureId = read().measures[0].id;
    await run(read().measures[0].aggregations.find(option => option.summarizeBy === "average")!.command!);
    expect(read().report.definition.measures[0]).toMatchObject({id: salesMeasureId, caption: "Average of Sales", summarizeBy: "average"});
    expect(s.snapshot().workbook.document().results.pivots[initial.pivotId].result.cells).toContainEqual(expect.objectContaining({
      coordinates: expect.objectContaining({measureId: salesMeasureId}), value: {kind: "number", value: 25}}));
    await run(read().fields.find(field => field.id === region.id)!.addCommands.find(option => option.area === "filters")!.command!);
    expect(read().report.definition.filters).toMatchObject([{fieldId: region.id, kind: "items", mode: "exclude", items: []}]);
    await run(area("filters")[0].removeCommand!);
    expect(read().report.definition.filters).toEqual([]);
    await run(area("values").find(item => item.fieldId === units.id)!.moveCommands.find(option => option.area === "rows")!.command!);
    expect(area("rows").map(item => item.name)).toEqual(["Units"]);
    expect(area("values")).toHaveLength(1);
    await run(area("values")[0].removeCommand!);
    expect(area("values")).toEqual([]);
    expect(s.snapshot().history.undoDepth).toBe(before.history.undoDepth + 7);
    for (let index = documents.length - 2; index >= 0; index--) {
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(documents[index]);
    }
    for (let index = 1; index < documents.length; index++) {
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(documents[index]);
    }
  } finally {s.dispose();}
});
