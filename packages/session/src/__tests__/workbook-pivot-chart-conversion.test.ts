import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {createWorkbookChartEditor} from "../workbook-chart-editor";
import {getWorkbookPivotChartInsertionReadModel} from "../workbook-pivot-chart-insertion";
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
it("converts through the editor, retains source and presentation, and enables regular source edits with exact history", async () => {
  const session = await fixture(), before = session.snapshot().workbook.document(), editor = createWorkbookChartEditor(session, "object-1");
  expect(editor.read()?.canConvertPivotChart).toBe(true);
  expect(session.snapshot().workbook.chartData("object-1")?.kind).toBe("pivot");
  expect(await editor.commands.convertPivotChart("object-1")).toBe(true);
  const after = session.snapshot().workbook.document();
  expect(after.sheetObjects["object-1"]).toEqual({...before.sheetObjects["object-1"], chart: {...before.sheetObjects["object-1"].chart, pivotChart: false}});
  expect(after.pivotTables).toEqual(before.pivotTables);
  expect(editor.read()?.isPivotChart).toBe(false);
  expect(session.snapshot().workbook.chartData("object-1")?.kind).toBe("ordinary");
  expect((await session.execute({kind: "session.setChartSource", objectId: "object-1", sheetId: "sheet-1", expectedRevision: session.snapshot().workbook.revision,
    source: {kind: "range", sheetId: "sheet-1", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}}})).status).toBe("committed");
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(after);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  editor.dispose(); session.dispose();
});
it("rejects stale, wrong-owner, protected and editing conversion", async () => {
  const session = await fixture(), command = {kind: "session.convertPivotChart" as const, objectId: "object-1", sheetId: "sheet-1", expectedRevision: session.snapshot().workbook.revision};
  expect(await session.execute({...command, sheetId: "missing"})).toMatchObject({status: "rejected", code: "stalePivotChart"});
  session.beginEdit("draft"); expect(await session.execute(command)).toMatchObject({status: "rejected", code: "editing"}); session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...defaults, editObjects: false}}});
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  const editor = createWorkbookChartEditor(session, "object-1"); expect(editor.read()?.canConvertPivotChart).toBe(false);
  expect(await session.execute({...command, expectedRevision: session.snapshot().workbook.revision})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  editor.dispose(); session.dispose();
});

it("rejects editor conversion for another object or a disposed editor without mutation", async () => {
  const session = await fixture(), editor = createWorkbookChartEditor(session, "object-1");
  try {
    const before = session.snapshot();
    expect(await editor.commands.convertPivotChart("other-object")).toBe(false);
    expect(session.snapshot()).toBe(before);
    editor.dispose();
    expect(await editor.commands.convertPivotChart("object-1")).toBe(false);
    expect(session.snapshot()).toBe(before);
  } finally {editor.dispose(); session.dispose();}
});
