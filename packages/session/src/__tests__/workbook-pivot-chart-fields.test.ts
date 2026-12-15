import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPivotChartInsertionReadModel} from "../workbook-pivot-chart-insertion";
import {getWorkbookPivotChartFieldsReadModel} from "../workbook-pivot-chart-fields";
async function fixture() {
  const session = createWorkbookSession({rows: 40, cols: 20}, () => {}), sheetId = "sheet-1";
  await session.pasteText("Month\tSales\nJan\t10\nFeb\t20");
  expect((await session.execute({kind: "pivot.create", name: "Revenue", sheetId, anchor: {row: 5, col: 5},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
  const read = getWorkbookPivotChartInsertionReadModel(session.snapshot(), "pivot-1");
  if (!read.enabled) throw new Error("Expected PivotChart insertion");
  expect((await session.execute({kind: "session.insertChart", expectedRevision: read.expectedRevision,
    definition: {...read.definition, anchor: {cell: {row: 5, col: 8}, offsetX: 0, offsetY: 0, width: 520, height: 340}}})).status).toBe("committed");
  return session;
}
it("derives field labels and filtered state and opens the current cross-sheet report without workbook history", async () => {
  const session = await fixture(), pivot = session.snapshot().workbook.pivotEditor("pivot-1")!.report;
  await session.execute({kind: "pivot.setDefinitions", updates: [{pivotId: pivot.id, definition: {...pivot.definition,
    filters: [{id: "months", kind: "items", fieldId: "month", mode: "include", items: ["Jan"]}]}}]});
  await session.execute({kind: "sheet.create", name: "Destination"});
  await session.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-2", anchor: {row: 3, col: 3}}]});
  const read = getWorkbookPivotChartFieldsReadModel(session.snapshot(), "object-1")!;
  expect(read.fields.map(field => [field.area, field.label, field.isFiltered])).toEqual([["filters", "Month", true], ["axis", "Month", true], ["values", "Sales", false]]);
  const before = session.snapshot(), command = read.fields[0].command!;
  expect((await session.execute(command)).status).toBe("unchanged");
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 3});
  expect(session.snapshot().selectedSheetObjectId).toBeNull();
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().history).toEqual(before.history);
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "stalePivotChart"}); session.dispose();
});
it("rejects editing, stale revisions, unavailable owners and converted charts", async () => {
  const session = await fixture(), command = getWorkbookPivotChartFieldsReadModel(session.snapshot(), "object-1")!.fields[0].command!;
  session.beginEdit("draft");
  expect(getWorkbookPivotChartFieldsReadModel(session.snapshot(), "object-1")!.fields).toHaveLength(2);
  expect(getWorkbookPivotChartFieldsReadModel(session.snapshot(), "object-1")!.fields.every(field => field.command === null)).toBe(true);
  expect((await session.execute(command)).status).toBe("rejected"); session.cancelEdit();
  expect(await session.execute({...command, pivotId: "missing"})).toMatchObject({status: "rejected", code: "stalePivotChart"});
  await session.execute({kind: "session.convertPivotChart", objectId: "object-1", sheetId: "sheet-1", expectedRevision: session.snapshot().workbook.revision});
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(getWorkbookPivotChartFieldsReadModel(session.snapshot(), "object-1")).toBeNull();
  expect(await session.execute({...command, expectedRevision: session.snapshot().workbook.revision})).toMatchObject({status: "rejected", code: "stalePivotChart"}); session.dispose();
});
