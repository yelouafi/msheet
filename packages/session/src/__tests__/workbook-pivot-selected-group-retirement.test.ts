import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, createWorkbookPivotInsertion, getWorkbookPivotEditorReadModel, getWorkbookPivotManualGroupingReadModel, getWorkbookPivotAxisFilterReadModel, getWorkbookPivotValueCalculationReadModel, getWorkbookContextMenuReadModel} from "../runtime";
import {getPivotManualGroupingMemberValue} from "@msheet/pivot";
async function fixture() {
  const s = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    expect(await s.pasteText("Region\tSales\nEast\t10\nNorth\t20\nSouth\t30\nWest\t40")).toMatchObject({status: "committed"});
    s.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 4, col: 1}}]});
    await s.clearHistory();
    const insertion = createWorkbookPivotInsertion(s), model = insertion.read();
    if (!model.enabled) throw Error("Expected insertable source");
    try {expect(await insertion.submit({name: "PivotTable1", initialFieldPlacement: "automatic", destination: {kind: "newSheet", name: model.newSheetName}})).toMatchObject({status: "committed"});}
    finally {insertion.dispose();}
    return s;
  } catch (error) {s.dispose(); throw error;}
}
it("preserves original grid-selected grouping, stable rename, filter and dependent calculation cleanup", async () => {
  const s = await fixture();
  try {
    const read = () => getWorkbookPivotEditorReadModel(s.snapshot())!;
    const initial = read(), region = initial.fields.find(field => field.name === "Region")!;
    s.select(initial.sheetId, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}]});
    const grouping = {groupCommand: getWorkbookContextMenuReadModel(s.snapshot(), "cell").sections.flatMap(section => section.items).find(item => item.id === "pivot.group")!.command};
    expect(grouping.groupCommand).toMatchObject({kind: "session.editPivotManualGrouping", fieldId: region.id, edit: {kind: "create", name: "Group1", memberIndices: [0, 1]}});
    expect(getWorkbookContextMenuReadModel(s.snapshot(), "cell").sections.flatMap(section => section.items).find(item => item.id === "pivot.group")).toMatchObject({enabled: true, command: grouping.groupCommand});
    const states = [s.snapshot().workbook.document()];
    expect(await s.execute(grouping.groupCommand!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    const manual = () => getWorkbookPivotManualGroupingReadModel(s.snapshot(), initial.pivotId, region.id)!;
    const groupId = manual().groups[0].id, groupValue = getPivotManualGroupingMemberValue(groupId), groupedId = `${region.id}:manual-group`;
    const tree = () => s.snapshot().workbook.document().results.pivots[initial.pivotId].result.rowTree;
    const value = (row: number, col: number) => s.snapshot().workbook.cell(initial.sheetId, {row, col})?.value;
    expect(tree().map(member => member.value)).toEqual([groupValue, "South", "West"]);
    expect(value(1, 0)).toBe("Group1"); expect(value(1, 1)).toEqual({kind: "number", value: 30});
    const memberId = tree()[0].id;
    const filter = () => getWorkbookPivotAxisFilterReadModel(s.snapshot(), initial.pivotId, groupedId)!;
    expect(filter().members.map(member => member.label)).toEqual(["Group1", "South", "West"]);
    expect(filter().target).toMatchObject({fieldId: groupedId});
    const groupIndex = filter().members.findIndex(member => member.label === "Group1");
    expect(await s.execute({...filter().target!, edit: {kind: "members", memberIndices: [groupIndex]}})).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().report.definition.filters).toEqual([{id: expect.any(String), kind: "axisItems", fieldId: groupedId, mode: "include", items: [groupValue]}]);
    expect(value(1, 0)).toBe("Group1"); expect(value(1, 1)).toEqual({kind: "number", value: 30});
    expect(await s.execute(filter().clearCommands.find(option => option.filterKind === "axisItems")!.command!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(manual()).toMatchObject({fieldName: "Region Groups", groups: [{id: groupId, name: "Group1", itemLabels: ["East", "North"]}]});
    const unchanged = s.snapshot();
    expect(await s.execute({...manual().target!, edit: {kind: "rename", fieldName: manual().fieldName, groups: [{id: groupId, name: "Group1"}]}})).toMatchObject({status: "unchanged"});
    expect(await s.execute({...manual().target!, edit: {kind: "rename", fieldName: manual().fieldName, groups: [{id: groupId, name: "West"}]}})).toMatchObject({status: "rejected", code: "invalidPivotManualGrouping"});
    expect(s.snapshot().workbook).toBe(unchanged.workbook); expect(s.snapshot().history).toEqual(unchanged.history);
    expect(await s.execute({...manual().target!, edit: {kind: "rename", fieldName: "Territories", groups: [{id: groupId, name: "Atlantic"}]}})).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().report.definition.manualGroupings).toEqual([{fieldId: region.id, fieldName: "Territories", groups: [{id: groupId, name: "Atlantic", items: ["East", "North"]}]}]);
    expect(tree()[0]).toMatchObject({id: memberId, value: groupValue}); expect(value(0, 0)).toBe("Territories");
    const salesId = read().measures[0].id;
    const calculation = () => getWorkbookPivotValueCalculationReadModel(s.snapshot(), initial.pivotId, salesId)!;
    expect(await s.execute(calculation().kinds.find(option => option.kind === "differenceFrom")!.command!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(await s.execute(calculation().items.find(item => item.label === "Atlantic")!.command!)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().measures[0].valueCalculation).toEqual({kind: "differenceFrom", baseFieldId: groupedId, baseItem: {kind: "item", value: groupValue}});
    s.select(initial.sheetId, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]});
    const ungroup = getWorkbookContextMenuReadModel(s.snapshot(), "cell").sections.flatMap(section => section.items).find(item => item.id === "pivot.ungroup")!.command!;
    expect(ungroup).toMatchObject({edit: {kind: "remove", groupIds: [groupId]}});
    expect(getWorkbookContextMenuReadModel(s.snapshot(), "cell").sections.flatMap(section => section.items).find(item => item.id === "pivot.ungroup")).toMatchObject({enabled: true, command: ungroup});
    expect(await s.execute(ungroup)).toMatchObject({status: "committed"}); states.push(s.snapshot().workbook.document());
    expect(read().report.definition.manualGroupings).toEqual([]); expect(tree().map(member => member.value)).toEqual(["East", "North", "South", "West"]); expect(read().measures[0].valueCalculation).toBeUndefined();
    for (let index = states.length - 2; index >= 0; index--) {await s.undo(); expect(s.snapshot().workbook.document()).toEqual(states[index]);}
    for (let index = 1; index < states.length; index++) {await s.redo(); expect(s.snapshot().workbook.document()).toEqual(states[index]);}
  } finally {s.dispose();}
});
