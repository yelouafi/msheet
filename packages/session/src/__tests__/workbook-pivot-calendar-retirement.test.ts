import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {buildDateSerial} from "@msheet/core/temporal";
import {getPivotDateGroupingFieldId} from "@msheet/pivot";
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotValueCalculationReadModel, getWorkbookPivotAxisPresentationReadModel} from "../runtime";
it("preserves original calendar hierarchies, effective fields and dependent calculation cleanup", async () => {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    const rows = [["Date", "Sales"], ...[[2024, 1, 5, 10], [2024, 3, 15, 20], [2025, 1, 10, 30], [2025, 4, 2, 40]].map(([year, month, day, sales]) => [String(buildDateSerial(year, month, day)), String(sales)])];
    expect(await s.pasteText(rows.map(row => row.join("\t")).join("\n"))).toMatchObject({status: "committed"});
    expect(await s.execute({kind: "cells.format", sheetId: "sheet-1", writes: [1, 2, 3, 4].map(row => ({row, col: 0, format: {displayFormat: "yyyy-mm-dd"}}))})).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 4, col: 1}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), date = initial.fields.find(field => field.name === "Date")!, salesId = initial.measures[0].id;
    const grouping = () => read().areas.find(area => area.area === "rows")!.items.find(item => item.fieldId === date.id)!.dateGrouping!;
    expect(grouping().selectedKey).toBe("none");
    expect(grouping().options.slice(0, 4).map(option => ({key: option.key, command: option.command}))).toMatchObject([
      {key: "none", command: {edit: {levels: []}}}, {key: "years", command: {edit: {levels: ["year"]}}},
      {key: "quarters", command: {edit: {levels: ["quarter"]}}}, {key: "months", command: {edit: {levels: ["month"]}}}]);
    const states = [s.snapshot().workbook.document()];
    expect(await s.execute(grouping().options.find(option => option.key === "yearsQuartersMonths")!.command!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().report.definition.dateGroupings).toEqual([{fieldId: date.id, levels: ["year", "quarter", "month"]}]);
    expect(read().retained!.fields.slice(-3)).toMatchObject([{name: "Years", dateGrouping: {level: "year"}}, {name: "Quarters", dateGrouping: {level: "quarter"}}, {name: "Months", dateGrouping: {level: "month"}}]);
    expect(s.snapshot().workbook.document().results.pivots[initial.pivotId].result.rowTree.map(year => ({value: year.value, quarters: year.children.map(quarter => quarter.value)}))).toEqual([{value: "2024", quarters: ["Q1"]}, {value: "2025", quarters: ["Q1", "Q2"]}]);
    expect(grouping().selectedKey).toBe("yearsQuartersMonths");
    expect(getWorkbookPivotAxisPresentationReadModel(s.snapshot(), initial.pivotId, date.id)).toBeNull();
    const calculation = () => getWorkbookPivotValueCalculationReadModel(s.snapshot(), initial.pivotId, salesId)!;
    const expectedFields = (["year", "quarter", "month"] as const).map((level, index) => ({id: getPivotDateGroupingFieldId(date.id, level), label: ["Years", "Quarters", "Months"][index]}));
    expect(calculation().fields.map(({id, label}) => ({id, label}))).toEqual(expectedFields);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(states[0]);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(states[1]);
    const target = grouping().options[1].command!;
    if (target.kind !== "session.editPivotGrouping") throw Error("Expected grouping command");
    const invalidBefore = s.snapshot();
    expect(await s.execute({...target, fieldId: initial.fields.find(field => field.name === "Sales")!.id})).toMatchObject({status: "rejected", code: "invalidPivotGrouping"});
    expect(s.snapshot().workbook).toBe(invalidBefore.workbook); expect(s.snapshot().history).toEqual(invalidBefore.history);
    const monthId = expectedFields[2].id;
    expect(await s.execute({...read().measures[0].target!, patch: {valueCalculation: {kind: "differenceFrom", baseFieldId: monthId, baseItem: {kind: "previous"}}}})).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(await s.execute(calculation().items.find(item => item.label === "January")!.command!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().measures[0].valueCalculation).toMatchObject({kind: "differenceFrom", baseFieldId: monthId, baseItem: {kind: "item"}});
    expect(await s.execute(grouping().options[0].command!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().measures[0].valueCalculation).toBeUndefined();
    expect(await s.execute(grouping().options.find(option => option.key === "yearsQuartersMonths")!.command!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(await s.execute(read().areas.find(area => area.area === "rows")!.items[0].moveCommands.find(option => option.area === "filters")!.command!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().report.definition.dateGroupings).toEqual([]);
    expect(read().areas.find(area => area.area === "filters")!.items).toHaveLength(1);
    for (let index = states.length - 2; index >= 0; index--) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(states[index]);}
    for (let index = 1; index < states.length; index++) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(states[index]);}
  } finally {s.dispose();}
});
