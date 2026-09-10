import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookSlicerInsertionReadModel} from "../workbook-slicer-insertion";
async function fixture() {
  const runtime = createWorkbookSession({rows: 20, cols: 15}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]});
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, definition,
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Other", sheetId: "sheet-2", anchor: {row: 8, col: 0}, definition, source: {kind: "existing", sourceId: "pivot-source-1"}})).status).toBe("committed");
  return runtime;
}

it("creates and selects a slicer with exact history and rejects stale insertion", async () => {
  const session = await fixture(); session.activateSheet("sheet-2");
  const read = getWorkbookSlicerInsertionReadModel(session.snapshot(), "pivot-1");
  if (!read.enabled) throw new Error("Expected insertion");
  expect(read.fields.map(field => field.name)).toEqual(["Amount"]);
  expect(read.fields[0].definition.name).toBe("Amount");
  const before = session.snapshot().workbook.document();
  const command = {kind: "session.insertSlicer" as const, expectedRevision: read.expectedRevision,
    definition: {...read.fields[0].definition, anchor: {cell: {row: 1, col: 4}, offsetX: 0, offsetY: 0, width: 230, height: 260}}};
  expect((await session.execute(command)).status).toBe("committed");
  expect(session.snapshot().selectedSheetObjectId).toBe("object-1");
  expect(session.snapshot().workbook.object("object-1")?.name).toBe("Amount");
  expect(session.snapshot().workbook.slicerMembers("object-1")?.members).toHaveLength(2);
  const after = session.snapshot().workbook.document();
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  const next = getWorkbookSlicerInsertionReadModel(session.snapshot(), "pivot-1");
  expect(next.enabled && next.fields[0].definition.name).toBe("Amount");
  session.beginEdit("draft"); expect(getWorkbookSlicerInsertionReadModel(session.snapshot(), "pivot-1").enabled).toBe(false);
  expect(await session.execute({...command, expectedRevision: session.snapshot().workbook.revision})).toMatchObject({status: "rejected", code: "unavailable"});
  session.cancelEdit(); session.dispose();
});

it("rejects invalid fields and protected creation without changing the workbook or stealing navigation", async () => {
  const session = await fixture(); session.activateSheet("sheet-2");
  const read = getWorkbookSlicerInsertionReadModel(session.snapshot(), "pivot-1");
  if (!read.enabled) throw new Error("Expected insertion");
  const definition = {...read.fields[0].definition, anchor: {cell: {row: 1, col: 4}, offsetX: 0, offsetY: 0, width: 230, height: 260}};
  const before = session.snapshot().workbook.document();
  expect((await session.execute({kind: "session.insertSlicer", expectedRevision: read.expectedRevision,
    definition: {...definition, slicer: {...definition.slicer, fieldId: "missing"}}})).status).toBe("rejected");
  expect(session.snapshot().workbook.document()).toEqual(before);
  const pending = session.execute({kind: "session.insertSlicer", expectedRevision: read.expectedRevision, definition});
  session.activateSheet("sheet-1");
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().activeSheetId).toBe("sheet-1"); expect(session.snapshot().selectedSheetObjectId).toBeNull();
  session.activateSheet("sheet-2");
  await session.execute({kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions: {...defaults, editObjects: false}}});
  expect(getWorkbookSlicerInsertionReadModel(session.snapshot(), "pivot-1").enabled).toBe(false);
  expect(await session.execute({kind: "session.insertSlicer", expectedRevision: session.snapshot().workbook.revision, definition})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  session.dispose();
});
