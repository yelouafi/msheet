import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotNumericGroupingReadModel, getWorkbookPivotAxisPresentationReadModel, getWorkbookPivotValueCalculationReadModel} from "../runtime";
it("preserves original numeric defaults, boundary buckets, dependent calculations and exact history", async () => {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText("Amount\tSales\n-5\t10\n0\t20\n9.5\t30\n10\t40\n19.99\t50\n20\t60\n30\t70\n35\t80")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 8, col: 1}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), amount = initial.fields.find(field => field.name === "Amount")!;
    expect(await s.execute(amount.addCommands.find(option => option.area === "rows")!.command!)).toMatchObject({status: "committed"});
    const grouping = () => getWorkbookPivotNumericGroupingReadModel(s.snapshot(), initial.pivotId, amount.id)!;
    expect(grouping()).toMatchObject({active: false, start: "-5", end: "35", step: "5"});
    const before = s.snapshot();
    expect(await s.execute({...grouping().target!, edit: {kind: "numeric", start: "0", end: "30", step: "10"}})).toMatchObject({status: "committed"});
    expect(read().report.definition.numericGroupings).toEqual([{fieldId: amount.id, start: {kind: "number", value: 0}, end: {kind: "number", value: 30}, step: {kind: "number", value: 10}}]);
    const groupedId = `${amount.id}:numeric-group`;
    expect(read().retained!.fields.at(-1)).toMatchObject({id: groupedId, name: "Amount Groups", numericGrouping: {sourceFieldId: amount.id}});
    expect(s.snapshot().workbook.document().results.pivots[initial.pivotId].result.rowTree.map(group => group.value)).toEqual(["<0", "0–<10", "10–<20", "20–30", ">30"]);
    expect(grouping()).toMatchObject({active: true, start: "0", end: "30", step: "10"});
    expect(getWorkbookPivotAxisPresentationReadModel(s.snapshot(), initial.pivotId, groupedId)!.sort.options[0].command).toMatchObject({fieldId: groupedId, edit: {kind: "sort", rule: null}});
    const salesId = read().measures.find(measure => measure.caption === "Sum of Sales")!.id;
    const measure = () => read().measures.find(measure => measure.id === salesId)!;
    const calculation = () => getWorkbookPivotValueCalculationReadModel(s.snapshot(), initial.pivotId, salesId)!;
    expect(calculation().fields.map(({id, label}) => ({id, label}))).toEqual([{id: groupedId, label: "Amount Groups"}]);
    const grouped = s.snapshot();
    expect(await s.execute({...measure().target!, patch: {valueCalculation: {kind: "runningTotal", baseFieldId: groupedId}}})).toMatchObject({status: "committed"});
    const running = s.snapshot(); expect(measure().valueCalculation).toEqual({kind: "runningTotal", baseFieldId: groupedId});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(grouped.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(running.workbook.document());
    await s.undo();
    const invalidBefore = s.snapshot();
    expect(await s.execute({...grouping().target!, edit: {kind: "numeric", start: "30", end: "0", step: "10"}})).toMatchObject({status: "rejected", code: "invalidPivotGrouping"});
    expect(s.snapshot().workbook).toBe(invalidBefore.workbook); expect(s.snapshot().history).toEqual(invalidBefore.history);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(read().report.definition.numericGroupings).toEqual([]);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(grouped.workbook.document());
    // Open difference mode to request the effective grouped members.
    expect(await s.execute(calculation().kinds.find(option => option.kind === "differenceFrom")!.command!)).toMatchObject({status: "committed"});
    const difference = s.snapshot(), zero = calculation().items.find(item => item.label === "0–<10")!;
    expect(zero.command).toMatchObject({patch: {valueCalculation: {kind: "differenceFrom", baseFieldId: groupedId, baseItem: {kind: "item", value: "0–<10"}}}});
    expect(await s.execute(zero.command!)).toMatchObject({status: "committed"});
    const explicit = s.snapshot();
    expect(await s.execute(grouping().clearCommand!)).toMatchObject({status: "committed"});
    const cleared = s.snapshot(); expect(read().report.definition.numericGroupings).toEqual([]); expect(measure().valueCalculation).toBeUndefined();
    for (const expected of [explicit, difference, grouped, before]) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document());}
    for (const expected of [grouped, difference, explicit, cleared]) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(expected.workbook.document());}
  } finally {s.dispose();}
});
