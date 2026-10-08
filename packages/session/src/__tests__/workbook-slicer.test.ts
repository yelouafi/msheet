import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookSlicerReadModel} from "../workbook-slicer";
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
  const result = getWorkbookSlicerReadModel(session.snapshot(), "object-1");
  if (!result) throw new Error("Expected slicer");
  return result;
}
it("selects shared reports through owned semantic commands with exact undo and redo", async () => {
  const session = await fixture(), before = session.snapshot().workbook.document(), initial = model(session);
  expect(initial.members.map(member => member.selected)).toEqual([true, true]);
  expect(initial).toMatchObject({selectedCount: 2, memberCount: 2});
  const command = initial.members[0].selectCommand!;
  expect((await session.execute(command)).status).toBe("committed");
  expect(model(session).members.map(member => member.selected)).toEqual([true, false]);
  expect(model(session)).toMatchObject({selectedCount: 1, memberCount: 2});
  for (const row of [0, 8]) expect(session.snapshot().workbook.cells("sheet-2", {start: {row, col: 0}, end: {row: row + 3, col: 3}}).map(entry => entry.cell.value)).toContainEqual({kind: "number", value: 3});
  const after = session.snapshot().workbook.document();
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  expect(initial.members.map(member => member.selected)).toEqual([true, true]);
  session.dispose();
});
it("distinguishes toggle, empty selection, and clearing and rejects invalid ownership and members", async () => {
  const session = await fixture();
  await session.execute(model(session).members[0].toggleCommand!);
  expect(model(session).members.map(member => member.selected)).toEqual([false, true]);
  await session.execute(model(session).noneCommand!);
  expect(model(session).selectionActive).toBe(true);
  expect(model(session).members.every(member => !member.selected)).toBe(true);
  expect(model(session)).toMatchObject({selectedCount: 0, memberCount: 2});
  await session.execute(model(session).clearCommand!);
  expect(model(session).selectionActive).toBe(false);
  const before = session.snapshot().workbook.document(), command = model(session).members[0].selectCommand!;
  expect(await session.execute({...command, sheetId: "sheet-2"})).toMatchObject({status: "rejected", code: "staleSlicer"});
  expect(await session.execute({...command, selection: {kind: "replace", keys: ["missing"]}})).toMatchObject({status: "rejected", code: "invalidSlicerSelection"});
  expect(session.snapshot().workbook.document()).toEqual(before);
  session.beginEdit("draft"); expect(model(session).clearCommand).toBeNull();
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "editing"});
  session.cancelEdit(); session.dispose();
});

it("disables commands for protected object and report owners", async () => {
  for (const sheetId of ["sheet-1", "sheet-2"]) {
    const session = await fixture();
    await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...defaults, editObjects: false, pivotTables: false}}});
    expect(model(session).enabled).toBe(false);
    expect(model(session).members[0].selectCommand).toBeNull();
    expect(await session.execute({kind: "session.selectSlicerMembers", objectId: "object-1", sheetId: "sheet-1", expectedRevision: session.snapshot().workbook.revision, selection: {kind: "clear"}})).toMatchObject({status: "rejected", code: "protected"});
    session.dispose();
  }
});
