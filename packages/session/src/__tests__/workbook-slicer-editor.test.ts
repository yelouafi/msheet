import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookSlicerEditorReadModel} from "../workbook-slicer-editor";
async function fixture() {
  const runtime = createWorkbookSession({rows: 20, cols: 15}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]});
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, definition,
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Other", sheetId: "sheet-2", anchor: {row: 8, col: 0}, definition, source: {kind: "existing", sourceId: "pivot-source-1"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1", "pivot-2"]}}})).status).toBe("committed");
  return runtime;
}

function model(session: ReturnType<typeof createWorkbookSession>) {
  return getWorkbookSlicerEditorReadModel(session.snapshot(), "object-1")!;
}
it("connects retained selections, removes filters on disconnection and deletion, and restores exact history", async () => {
  const session = await fixture();
  await session.execute(model(session).connections[1].command!);
  await session.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]});
  const before = session.snapshot().workbook.document(), command = model(session).connections[1].command!;
  expect((await session.execute(command)).status).toBe("committed");
  for (const row of [0, 8]) expect(session.snapshot().workbook.cells("sheet-2", {start: {row, col: 0}, end: {row: row + 3, col: 3}}).map(entry => entry.cell.value)).toContainEqual({kind: "number", value: 3});
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.execute({...model(session).target!, edit: {kind: "rename", name: " Filtered amounts "}});
  expect(model(session).name).toBe("Filtered amounts");
  await session.execute(model(session).connections[0].command!);
  expect(model(session).connections[1].command).toBeNull();
  expect(session.snapshot().workbook.document().pivotTables["pivot-1"].definition.filters).toHaveLength(0);
  expect(session.snapshot().workbook.document().pivotTables["pivot-2"].definition.filters).toHaveLength(1);
  await session.execute(model(session).deleteCommand!);
  expect(session.snapshot().workbook.object("object-1")).toBeUndefined();
  expect(session.snapshot().workbook.document().pivotTables["pivot-2"].definition.filters).toHaveLength(0);
  for (let i = 0; i < 4; i++) await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("rejects incompatible, empty, stale-owner and protected changes without publishing", async () => {
  const session = await fixture(), target = model(session).target!, before = session.snapshot().workbook.document();
  for (const pivotIds of [[], ["missing"], ["pivot-1", "pivot-1"]]) expect(await session.execute({...target, edit: {kind: "connections", pivotIds}})).toMatchObject({status: "rejected", code: "invalidSlicerConnections"});
  expect(await session.execute({...target, sheetId: "sheet-2", edit: {kind: "delete"}})).toMatchObject({status: "rejected", code: "staleSlicer"});
  expect(await session.execute({...target, edit: {kind: "rename", name: " "}})).toMatchObject({status: "rejected", code: "invalidSlicerName"});
  expect(session.snapshot().workbook.document()).toEqual(before);
  await session.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]});
  await session.execute({kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions: {...defaults, pivotTables: false}}});
  expect(model(session).connections).toHaveLength(2);
  expect(model(session).connections.every(connection => connection.command === null)).toBe(true);
  expect(model(session).deleteCommand).toBeNull(); expect(model(session).target).not.toBeNull();
  expect(await session.execute({...model(session).target!, edit: {kind: "connections", pivotIds: ["pivot-1"]}})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(await session.execute({...model(session).target!, edit: {kind: "delete"}})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  session.dispose();
});
