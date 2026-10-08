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
it("preserves all original repeated-measure percentage calculations and exact history", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), sales = initial.fields.find(field => field.name === "Sales")!;
    const before = s.snapshot();
    expect(await s.execute(sales.addCommands.find(option => option.area === "values")!.command!)).toMatchObject({status: "committed"});
    const duplicateId = read().measures[2].id, added = s.snapshot();
    const measure = () => read().report.definition.measures.find(measure => measure.id === duplicateId)!;
    const control = () => read().measures.find(measure => measure.id === duplicateId)!;
    expect(measure()).toEqual({id: duplicateId, sourceFieldId: sales.id, caption: "Sum of Sales2", summarizeBy: "sum"});
    const states = [added.workbook.document()];
    const scenarios = [
      ["percentOfGrandTotal", "% of Grand Total", [0.4, 0.6, 1]],
      ["percentOfRowTotal", "% of Row Total", [1, 1, 1]],
      ["percentOfColumnTotal", "% of Column Total", [0.4, 0.6, 1]],
      ["percentOfParentRowTotal", "% of Parent Row Total", [0.4, 0.6]],
      ["percentOfParentColumnTotal", "% of Parent Column Total", [1, 1]],
    ] as const;
    const check = (expected: readonly number[]) => expected.forEach((value, index) => {
      expect(s.snapshot().workbook.cell(initial.sheetId, {row: index + 1, col: 3})?.value).toEqual({kind: "number", value: expect.closeTo(value, 10)});
      expect(s.snapshot().workbook.cell(initial.sheetId, {row: index + 1, col: 3})?.format?.displayFormat).toBe("0.00%");
    });
    for (const [kind, caption, expected] of scenarios) {
      const previous = s.snapshot();
      expect(await s.execute({...control().target!, patch: {caption, displayFormat: null, valueCalculation: {kind}}})).toMatchObject({status: "committed"});
      expect(measure()).toEqual({id: duplicateId, sourceFieldId: sales.id, caption, summarizeBy: "sum", valueCalculation: {kind}});
      expect(control()).toMatchObject({caption, valueCalculation: {kind}});
      expect(s.snapshot().workbook.cell(initial.sheetId, {row: 0, col: 3})?.value).toBe(caption);
      expect(s.snapshot().workbook.cell(initial.sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 20});
      check(expected);
      expect(s.snapshot().history.undoDepth).toBe(previous.history.undoDepth + 1);
      states.push(s.snapshot().workbook.document());
    }
    for (let index = states.length - 2; index >= 0; index--) {
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(states[index]);
      if (index) check(scenarios[index - 1][2]);
    }
    expect(measure()).toEqual({id: duplicateId, sourceFieldId: sales.id, caption: "Sum of Sales2", summarizeBy: "sum"});
    expect(s.snapshot().workbook.cell(initial.sheetId, {row: 1, col: 3})?.value).toEqual({kind: "number", value: 20});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(added.workbook.document());
    for (let index = 1; index < states.length; index++) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(states[index]); check(scenarios[index - 1][2]);}
  } finally {s.dispose();}
});
