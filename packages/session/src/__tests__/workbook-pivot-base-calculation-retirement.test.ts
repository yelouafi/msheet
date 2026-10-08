import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotValueCalculationReadModel} from "../runtime";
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
it("preserves original base-field differences, running totals and ranks with exact history", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), region = initial.fields.find(field => field.name === "Region")!, sales = initial.fields.find(field => field.name === "Sales")!;
    const before = s.snapshot();
    expect(await s.execute(sales.addCommands.find(option => option.area === "values")!.command!)).toMatchObject({status: "committed"});
    const duplicateId = read().measures[2].id, added = s.snapshot();
    const control = () => read().measures.find(measure => measure.id === duplicateId)!;
    const calculation = () => getWorkbookPivotValueCalculationReadModel(s.snapshot(), initial.pivotId, duplicateId)!;
    expect(calculation()).toMatchObject({kind: "normal", needsField: false, needsItem: false, fields: [{id: region.id, label: "Region"}]});
    const states = [added.workbook.document()];
    const scenarios = [
      {kind: "differenceFrom", caption: "Difference From Previous", expected: [null, 10, null], percentage: false},
      {kind: "differenceFrom", caption: "Difference From East", expected: [0, 10], percentage: false, explicit: true},
      {kind: "percentDifferenceFrom", caption: "% Difference From Previous", expected: [null, 0.5, null], percentage: true},
      {kind: "runningTotal", caption: "Running Total", expected: [20, 50, 50], percentage: false},
      {kind: "percentRunningTotal", caption: "% Running Total", expected: [0.4, 1, 1], percentage: true},
      {kind: "rankSmallestToLargest", caption: "Rank Smallest to Largest", expected: [1, 2, null], percentage: false},
      {kind: "rankLargestToSmallest", caption: "Rank Largest to Smallest", expected: [2, 1, null], percentage: false},
    ] as const;
    const check = (scenario: typeof scenarios[number]) => {
      scenario.expected.forEach((value, index) => expect(s.snapshot().workbook.cell(initial.sheetId, {row: index + 1, col: 3})?.value ?? null)
        .toEqual(value === null ? null : {kind: "number", value: expect.closeTo(value, 10)}));
      expect(s.snapshot().workbook.cell(initial.sheetId, {row: 2, col: 3})?.format?.displayFormat).toBe(scenario.percentage ? "0.00%" : undefined);
    };
    for (const scenario of scenarios) {
      const previous = s.snapshot();
      const valueCalculation = scenario.kind === "differenceFrom" || scenario.kind === "percentDifferenceFrom"
        ? {kind: scenario.kind, baseFieldId: region.id, baseItem: "explicit" in scenario ? {kind: "item" as const, value: "East"} : {kind: "previous" as const}}
        : {kind: scenario.kind, baseFieldId: region.id};
      if ("explicit" in scenario) {
        expect(calculation().items.filter(item => item.label !== null).map(item => item.label)).toEqual(["East", "West"]);
        expect(calculation().items.find(item => item.label === "East")!.command).toMatchObject({patch: {valueCalculation}});
      }
      expect(await s.execute({...control().target!, patch: {caption: scenario.caption, displayFormat: null, valueCalculation}})).toMatchObject({status: "committed"});
      expect(control()).toMatchObject({id: duplicateId, caption: scenario.caption, valueCalculation});
      expect(control().displayFormat).toBeUndefined();
      expect(calculation()).toMatchObject({kind: scenario.kind, baseFieldId: region.id, needsField: true});
      if (scenario.kind === "differenceFrom" || scenario.kind === "percentDifferenceFrom") {
        expect(calculation().selectedItemKey).toBe("explicit" in scenario ? "item-0" : "previous");
        expect(calculation().items.filter(item => item.label !== null).map(item => item.label)).toEqual(["East", "West"]);
      }
      check(scenario);
      expect(s.snapshot().workbook.cell(initial.sheetId, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 20});
      expect(s.snapshot().history.undoDepth).toBe(previous.history.undoDepth + 1);
      states.push(s.snapshot().workbook.document());
    }
    for (let index = states.length - 2; index >= 0; index--) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(states[index]); if (index) check(scenarios[index - 1]);}
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(added.workbook.document());
    for (let index = 1; index < states.length; index++) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(states[index]); check(scenarios[index - 1]);}
  } finally {s.dispose();}
});
