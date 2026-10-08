import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotEditorReadModel} from "../workbook-pivot-editor";
import type {WorkbookPivotFieldEdit} from "../workbook-pivot-field-edit";
async function fixture() {
  const session = createWorkbookSession({rows: 40, cols: 25}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Month\tRegion\tSales\nJan\tEast\t10\nJan\tWest\t20\nFeb\tEast\t30");
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 8, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["month", "region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: ["region"], filters: [],
      measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = () => getWorkbookPivotEditorReadModel(session.snapshot(), "pivot-1")!;
  const edit = (edit: WorkbookPivotFieldEdit) => {const model = read(); return session.execute({kind: "session.editPivotField",
    pivotId: model.pivotId, sheetId: model.sheetId, expectedRevision: model.expectedRevision, edit});};
  return {session, read, edit};
}
it("adds numeric/text values and item filters with unique identities and captions", async () => {
  const {session, read, edit} = await fixture(), initial = read();
  expect(initial.fields.find(field => field.id === "month")!.addCommands.find(option => option.area === "rows")!.command).toBeNull();
  const add = initial.fields.find(field => field.id === "sales")!.addCommands.find(option => option.area === "values")!.command!;
  expect((await session.execute(add)).status).toBe("committed");
  expect((await edit({kind: "add", area: "values", fieldId: "sales"})).status).toBe("committed");
  expect((await edit({kind: "add", area: "values", fieldId: "month", toIndex: 0})).status).toBe("committed");
  const measures = read().report.definition.measures;
  expect(measures.map(measure => [measure.caption, measure.summarizeBy])).toEqual([
    ["Count of Month", "count"], ["Sales", "sum"], ["Sum of Sales", "sum"], ["Sum of Sales2", "sum"]]);
  expect(new Set(measures.map(measure => measure.id)).size).toBe(4);
  expect((await edit({kind: "add", area: "filters", fieldId: "region"})).status).toBe("committed");
  expect(read().report.definition.filters).toMatchObject([{kind: "items", fieldId: "region", mode: "exclude", items: []}]);
  const before = session.snapshot().workbook;
  expect((await edit({kind: "add", area: "filters", fieldId: "region"})).status).toBe("rejected");
  expect(session.snapshot().workbook).toBe(before);
  expect(initial.report.definition.measures).toHaveLength(1);
  session.dispose();
});
it("moves axes, reorders existing measures, and restores the exact report with undo", async () => {
  const {session, read, edit} = await fixture();
  const original = session.snapshot().workbook.document();
  expect((await edit({kind: "move", fromArea: "rows", toArea: "columns", itemId: "month", toIndex: 0})).status).toBe("committed");
  expect(read().report.definition).toMatchObject({rowFieldIds: [], columnFieldIds: ["month", "region"]});
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(original);
  expect((await edit({kind: "add", area: "values", fieldId: "sales"})).status).toBe("committed");
  const before = read().report.definition.measures;
  const descriptor = read().areas.find(area => area.area === "values")!.items[1].moveEarlierCommand!;
  expect((await session.execute(descriptor)).status).toBe("committed");
  expect(read().report.definition.measures).toEqual([before[1], before[0]]);
  expect((await session.execute(descriptor)).status).toBe("rejected");
  session.dispose();
});
it("prunes orphaned axis features and resets calculations while preserving unrelated presentation", async () => {
  const {session, read, edit} = await fixture(), base = read().report.definition;
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...base,
    showItemsWithNoDataFieldIds: ["month", "region"], subtotals: [{fieldId: "month", mode: "automatic"}],
    sort: [{fieldId: "month", direction: "ascending", by: {kind: "label"}}, {fieldId: "region", direction: "ascending", by: {kind: "label"}}],
    measures: [{...base.measures[0], valueCalculation: {kind: "runningTotal", baseFieldId: "month"}}],
    reportLayout: "outline", repeatItemLabels: false,
  }}]})).status).toBe("committed");
  expect((await edit({kind: "remove", area: "rows", itemId: "month"})).status).toBe("committed");
  expect(read().report.definition).toMatchObject({rowFieldIds: [], showItemsWithNoDataFieldIds: ["region"], subtotals: [],
    sort: [{fieldId: "region"}], reportLayout: "outline", repeatItemLabels: false});
  expect(read().report.definition.measures[0].valueCalculation?.kind ?? "normal").toBe("normal");
  session.dispose();
});
it("rejects invalid area, position, duplicate axes and unknown identities without publication", async () => {
  const {session, edit} = await fixture(), before = session.snapshot().workbook;
  for (const operation of [
    {kind: "add", area: "rows", fieldId: "region"},
    {kind: "add", area: "rows", fieldId: "missing"},
    {kind: "add", area: "rows", fieldId: "sales", toIndex: -1},
    {kind: "add", area: "unknown", fieldId: "sales"},
    {kind: "move", fromArea: "values", toArea: "rows", itemId: "missing"},
    {kind: "remove", area: "rows", itemId: "missing"},
  ]) {
    expect((await edit(operation as WorkbookPivotFieldEdit)).status).toBe("rejected");
    expect(session.snapshot().workbook).toBe(before);
  }
  session.dispose();
});
it("retains grouping features across axes and removes them when their source field leaves the axes", async () => {
  const {getPivotManualGroupingFieldId} = await import("@msheet/pivot");
  const {session, read, edit} = await fixture(), grouped = getPivotManualGroupingFieldId("month"), base = read().report.definition;
  const outcome = await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...base,
    manualGroupings: [{fieldId: "month", fieldName: "Period", groups: [{id: "early", name: "Early", items: ["Jan", "Feb"]}]}],
    sort: [{fieldId: "month", direction: "descending", by: {kind: "label"}}],
    showItemsWithNoDataFieldIds: ["month"], subtotals: [{fieldId: "month", mode: "automatic"}],
  }}]});
  if (outcome.status !== "committed") throw new Error(JSON.stringify(outcome));
  expect(read().fields.map(field => field.id)).toEqual(["month", "region", "sales"]);
  expect((await edit({kind: "move", fromArea: "rows", toArea: "columns", itemId: "month"})).status).toBe("committed");
  expect(read().report.definition.manualGroupings).toHaveLength(1);
  expect(read().report.definition.sort[0].fieldId).toBe("month");
  expect(read().retained!.fields.some(field => field.id === grouped)).toBe(true);
  expect((await edit({kind: "move", fromArea: "columns", toArea: "filters", itemId: "month"})).status).toBe("committed");
  expect(read().report.definition).toMatchObject({manualGroupings: [], sort: [], showItemsWithNoDataFieldIds: [], subtotals: [],
    filters: [{kind: "items", fieldId: "month"}]});
  session.dispose();
});
it("removes measure-dependent rules but keeps unrelated filters and item identities", async () => {
  const {session, read, edit} = await fixture(), base = read().report.definition;
  expect((await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...base,
    filters: [{kind: "items", id: "item-region", fieldId: "region", mode: "exclude", items: ["West"]},
      {kind: "value", id: "sales-positive", fieldId: "month", measureId: "sales", operator: "greaterThan", value: {kind: "number", value: 0}}],
    sort: [{fieldId: "month", direction: "descending", by: {kind: "value", measureId: "sales"}}],
  }}]})).status).toBe("committed");
  expect((await edit({kind: "add", area: "values", fieldId: "sales"})).status).toBe("committed");
  expect((await edit({kind: "remove", area: "values", itemId: "sales"})).status).toBe("committed");
  expect(read().report.definition.filters).toEqual([{kind: "items", id: "item-region", fieldId: "region", mode: "exclude", items: ["West"]}]);
  expect(read().report.definition.sort).toEqual([]);
  const oldFilter = read().report.definition.filters[0];
  expect((await edit({kind: "add", area: "filters", fieldId: "month", toIndex: 0})).status).toBe("committed");
  const second = read().areas.find(area => area.area === "filters")!.items[1];
  expect((await session.execute(second.moveEarlierCommand!)).status).toBe("committed");
  expect(read().report.definition.filters[0]).toEqual(oldFilter);
  session.dispose();
});
