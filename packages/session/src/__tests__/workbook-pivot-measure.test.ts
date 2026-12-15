import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
import type {WorkbookPivotMeasurePatch} from "../workbook-pivot-measure";
async function fixture() {
  const session = createWorkbookSession({rows: 40, cols: 20}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Region\tSales\nEast\t10\nEast\t20\nWest\t30");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 8, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [
      {id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"},
      {id: "count", sourceFieldId: "sales", caption: "Count", summarizeBy: "count", valueCalculation: {kind: "percentOfGrandTotal"}}]}})).status).toBe("committed");
  const read = () => getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
  const patch = (patch: WorkbookPivotMeasurePatch, measureId = "sales") => session.execute({...read().measures[0]!.target!, measureId, patch});
  return {session, read, patch};
}
it("recalculates all aggregations through descriptors with exact undo and stale rejection", async () => {
  const {session, read} = await fixture(), initial = read(), before = session.snapshot().workbook.document();
  for (const [summarizeBy, expected] of [["average", 15], ["min", 10], ["max", 20], ["count", 2], ["countNumbers", 2], ["sum", 30]] as const) {
    const command = read().measures[0]!.aggregations.find(option => option.summarizeBy === summarizeBy)!.command!;
    expect((await session.execute(command)).status).toBe("committed");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 9, col: 6})?.value).toEqual({kind: "number", value: expected});
    expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  }
  for (let i = 0; i < 6; i++) await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before);
  expect(initial.measures[0]!.summarizeBy).toBe("sum"); session.dispose();
});
it("merges captions and formats while preserving identity and value calculations", async () => {
  const {session, read, patch} = await fixture(), initial = read();
  expect((await patch({caption: "  Revenue  ", displayFormat: "0.00"})).status).toBe("committed");
  expect(read().measures[0]).toMatchObject({id: "sales", sourceFieldId: "sales", caption: "Revenue", displayFormat: "0.00", summarizeBy: "sum"});
  expect(read().report.definition.measures[1]).toEqual(initial.report.definition.measures[1]);
  expect((await patch({summarizeBy: "max", displayFormat: undefined})).status).toBe("committed");
  expect(read().measures[0]!.displayFormat).toBe("0.00");
  expect((await patch({displayFormat: null})).status).toBe("committed");
  expect(read().measures[0]!.displayFormat).toBeUndefined();
  expect((await patch({caption: "Ratio"}, "count")).status).toBe("committed");
  expect(read().measures[1]!.valueCalculation).toEqual({kind: "percentOfGrandTotal"}); session.dispose();
});
it("rejects malformed settings, unknown measures and protection without publication", async () => {
  const {session, read, patch} = await fixture(), before = session.snapshot().workbook;
  for (const input of [{caption: ""}, {caption: " COUNT "}, {caption: "x".repeat(256)}, {summarizeBy: "unknown"},
    {displayFormat: 3}, {sourceFieldId: "region"}, {valueCalculation: {kind: "unknown"}}]) {
    expect((await patch(input as WorkbookPivotMeasurePatch)).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(before);
  }
  expect((await patch({caption: "Missing"}, "missing")).status).toBe("rejected");
  const target = read().measures[0]!.target!;
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, pivotTables: false}}});
  expect(read().measures).toHaveLength(2);
  expect(read().measures.every(measure => !measure.target && measure.aggregations.every(option => !option.command))).toBe(true);
  expect((await session.execute({...target, expectedRevision: session.snapshot().workbook.revision, patch: {caption: "Forged"}})).status).toBe("rejected");
  session.dispose();
});
it("exposes all show-values-as modes and applies retained base-item descriptors", async () => {
  const {getWorkbookPivotValueCalculationReadModel} = await import("../workbook-pivot-value-calculation");
  const {session, patch} = await fixture();
  const read = () => getWorkbookPivotValueCalculationReadModel(session.snapshot(), "pivot-1", "sales")!;
  const original = session.snapshot().workbook.document();
  expect(read().kinds).toHaveLength(12);
  for (const [kind, expectedEast, expectedWest] of [
    ["percentOfGrandTotal", 0.5, 0.5], ["percentOfRowTotal", 1, 1], ["percentOfColumnTotal", 0.5, 0.5],
    ["percentOfParentRowTotal", 0.5, 0.5], ["percentOfParentColumnTotal", 1, 1],
    ["runningTotal", 30, 60], ["percentRunningTotal", 0.5, 1], ["rankSmallestToLargest", 1, 1], ["rankLargestToSmallest", 1, 1],
  ] as const) {
    const command = read().kinds.find(option => option.kind === kind)!.command!;
    expect((await session.execute(command)).status).toBe("committed");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 9, col: 6})?.value).toEqual({kind: "number", value: expectedEast});
    expect(session.snapshot().workbook.cell("sheet-1", {row: 10, col: 6})?.value).toEqual({kind: "number", value: expectedWest});
    expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(original);
  }
  for (const kind of ["differenceFrom", "percentDifferenceFrom"] as const) {
    expect((await session.execute(read().kinds.find(option => option.kind === kind)!.command!)).status).toBe("committed");
    expect(read()).toMatchObject({needsField: true, needsItem: true, baseFieldId: "region", selectedItemKey: "previous"});
    expect(read().items.map(item => item.label)).toEqual([null, null, "East", "West"]);
    const east = read().items.find(item => item.label === "East")!;
    expect((await session.execute(east.command!)).status).toBe("committed");
    expect(session.snapshot().workbook.cell("sheet-1", {row: 10, col: 6})?.value).toEqual({kind: "number", value: 0});
    expect(read().selectedItemKey).toBe("item-0");
    await session.undo(); await session.undo();
  }
  expect((await patch({valueCalculation: {kind: "runningTotal", baseFieldId: "sales"}})).status).toBe("rejected");
  expect((await patch({valueCalculation: {kind: "normal"}})).status).toBe("committed");
  expect(read().needsField).toBe(false);
  session.dispose();
});
it("disables base-dependent calculations without axes and resolves grouped base fields", async () => {
  const {getWorkbookPivotValueCalculationReadModel} = await import("../workbook-pivot-value-calculation");
  const {session, read} = await fixture();
  const before = read().report.definition;
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...before, rowFieldIds: []}}]})).status).toBe("committed");
  const axisless = getWorkbookPivotValueCalculationReadModel(session.snapshot(), "pivot-1", "sales")!;
  expect(axisless.kinds.filter(option => !option.command).map(option => option.kind)).toEqual([
    "differenceFrom", "percentDifferenceFrom", "runningTotal", "percentRunningTotal", "rankSmallestToLargest", "rankLargestToSmallest"]);
  await session.undo();
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...before,
    manualGroupings: [{fieldId: "region", fieldName: "Grouped region", groups: [{id: "all", name: "All regions", items: ["East", "West"]}]}],
    measures: before.measures.map(measure => measure.id === "sales" ? {...measure, valueCalculation: {kind: "differenceFrom", baseFieldId: "region", baseItem: {kind: "item", value: "East"}}} : measure),
  }}]})).status).toBe("committed");
  const grouped = getWorkbookPivotValueCalculationReadModel(session.snapshot(), "pivot-1", "sales")!;
  expect(grouped.selectedItemKey).toBe("item-0");
  expect(grouped.fields.map(field => field.label)).toEqual(["Grouped region"]);
  expect(grouped.items.map(item => item.label)).toEqual([null, null, "All regions"]);
  expect((await session.execute(grouped.items[2]!.command!)).status).toBe("committed");
  session.dispose();
});
it("renames automatic aggregation captions uniquely while preserving custom captions and exact history", async () => {
  const {session, read, patch} = await fixture();
  await patch({caption: "Average of Sales"}, "count"); await patch({caption: "Sum of Sales2"});
  const before = session.snapshot().workbook.document();
  expect((await patch({summarizeBy: "average"})).status).toBe("committed");
  expect(read().measures[0]).toMatchObject({caption: "Average of Sales2", summarizeBy: "average"});
  const after = session.snapshot().workbook.document();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  await patch({caption: "Revenue", summarizeBy: "max"});
  await patch({summarizeBy: "sum"}); expect(read().measures[0].caption).toBe("Revenue");
  await patch({caption: "Sum of Sales02"}); await patch({summarizeBy: "average"});
  expect(read().measures[0].caption).toBe("Sum of Sales02"); session.dispose();
});

it("reports duplicate measure captions without changing document or history", async () => {
  const {session, patch} = await fixture(), before = session.snapshot();
  expect(await patch({caption: " COUNT "})).toMatchObject({status: "rejected", code: "duplicatePivotMeasureCaption"});
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().history).toEqual(before.history);
  expect(await patch({caption: ""})).toMatchObject({status: "rejected", code: "invalidPivotMeasureCaption"});
  session.dispose();
});

it("identifies invalid captions without changing document or history", async () => {
  const {session, patch} = await fixture(), before = session.snapshot();
  for (const caption of ["", "   ", "x".repeat(256)]) {
    expect(await patch({caption})).toMatchObject({status: "rejected", code: "invalidPivotMeasureCaption"});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().history).toEqual(before.history);
  }
  session.dispose();
});
