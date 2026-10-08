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
it("keeps original generated captions unique as repeated measures change aggregation", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const sales = read().fields.find(field => field.name === "Sales")!;
    const add = () => read().fields.find(field => field.id === sales.id)!.addCommands.find(option => option.area === "values")!.command!;
    const states = [s.snapshot().workbook.document()];
    expect(await s.execute(add())).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    const duplicateId = read().measures[2].id;
    expect(await s.execute(read().measures[2].aggregations.find(option => option.summarizeBy === "average")!.command!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().measures[2]).toMatchObject({id: duplicateId, caption: "Average of Sales", summarizeBy: "average"});
    expect(await s.execute(add())).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().measures[3]).toMatchObject({caption: "Sum of Sales2", summarizeBy: "sum"});
    expect(read().measures[3].id).not.toBe(duplicateId);
    expect(await s.execute(read().measures[2].aggregations.find(option => option.summarizeBy === "sum")!.command!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().measures[2]).toMatchObject({id: duplicateId, caption: "Sum of Sales3", summarizeBy: "sum"});
    expect(new Set(read().measures.map(measure => measure.caption.toLowerCase())).size).toBe(4);
    expect(s.snapshot().history.undoDepth).toBe(5);
    for (let index = states.length - 2; index >= 0; index--) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(states[index]);}
    for (let index = 1; index < states.length; index++) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(states[index]);}
  } finally {s.dispose();}
});
it("validates original custom captions and preserves trimmed names across aggregation changes", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), id = initial.measures[1].id, before = s.snapshot();
    const measure = () => read().measures.find(measure => measure.id === id)!;
    expect(measure().target).toMatchObject({kind: "session.patchPivotMeasure", pivotId: initial.pivotId, measureId: id});
    for (const input of [{...measure().target!, measureId: "missing-measure", patch: {caption: "Net Sales"}},
      {...measure().target!, patch: {caption: "   "}}, {...measure().target!, patch: {caption: "x".repeat(256)}}]) {
      expect(await s.execute(input)).toMatchObject({status: "rejected"}); expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    }
    expect(await s.execute({...measure().target!, patch: {caption: "  Net Sales  "}})).toMatchObject({status: "committed"});
    const renamed = s.snapshot();
    expect(measure()).toMatchObject({id, caption: "Net Sales", summarizeBy: "sum"});
    expect(renamed.workbook.cell(initial.sheetId, {row: 0, col: 2})?.value).toBe("Net Sales"); expect(renamed.history.undoDepth).toBe(2);
    expect(await s.execute({...measure().target!, patch: {caption: " Net Sales "}})).toMatchObject({status: "unchanged"}); expect(s.snapshot().history).toEqual(renamed.history);
    expect(await s.execute(measure().aggregations.find(option => option.summarizeBy === "average")!.command!)).toMatchObject({status: "committed"});
    const averaged = s.snapshot(); expect(measure()).toMatchObject({id, caption: "Net Sales", summarizeBy: "average"});
    expect(averaged.workbook.cell(initial.sheetId, {row: 0, col: 2})?.value).toBe("Net Sales"); expect(averaged.history.undoDepth).toBe(3);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(renamed.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(s.snapshot().workbook.cell(initial.sheetId, {row: 0, col: 2})?.value).toBe("Sum of Sales");
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(averaged.workbook.document());
  } finally {s.dispose();}
});
it("updates the original caption and trimmed number format atomically and clears the override", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), id = initial.measures[1].id, before = s.snapshot();
    const measure = () => read().measures.find(measure => measure.id === id)!;
    expect(initial.numberFormatSettings).toMatchObject({currencySymbol: expect.any(String), decimalSeparator: expect.any(String), thousandsSeparator: expect.any(String)});
    expect(await s.execute({...measure().target!, patch: {caption: "Net Sales", displayFormat: "x".repeat(256)}})).toMatchObject({status: "rejected"});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().history).toEqual(before.history);
    expect(await s.execute({...measure().target!, patch: {caption: "  Net Sales  ", displayFormat: '  "$"#,##0.00  '}})).toMatchObject({status: "committed"});
    const formatted = s.snapshot();
    expect(measure()).toMatchObject({id, caption: "Net Sales", summarizeBy: "sum", displayFormat: '"$"#,##0.00'});
    expect(formatted.workbook.cell(initial.sheetId, {row: 1, col: 2})?.format?.displayFormat).toBe('"$"#,##0.00');
    expect(formatted.history.undoDepth).toBe(2);
    expect(await s.execute({...measure().target!, patch: {displayFormat: null}})).toMatchObject({status: "committed"});
    const cleared = s.snapshot(); expect(measure().displayFormat).toBeUndefined(); expect(cleared.history.undoDepth).toBe(3);
    await s.undo(); expect(measure().displayFormat).toBe('"$"#,##0.00'); expect(s.snapshot().workbook.document()).toEqual(formatted.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); await s.redo(); expect(s.snapshot().workbook.document()).toEqual(cleared.workbook.document());
  } finally {s.dispose();}
});
