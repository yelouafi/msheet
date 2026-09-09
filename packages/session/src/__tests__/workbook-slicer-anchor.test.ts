import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {getWorkbookSlicerReadModel} from "../workbook-slicer";
import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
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

it("moves only slicer presentation with owned anchors, exact history and stale ownership guards", async () => {
  const session = await fixture();
  await session.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]});
  const before = session.snapshot().workbook.document(), object = session.snapshot().workbook.object("object-1")!;
  const anchor = {...object.anchor, cell: {row: 5, col: 6}, width: 400};
  const command = {kind: "session.setSlicerAnchor" as const, objectId: "object-1", sheetId: "sheet-1", expectedRevision: session.snapshot().workbook.revision, anchor};
  const pending = session.execute(command); anchor.width = 900;
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().workbook.object("object-1")?.anchor).toEqual({...anchor, width: 400});
  expect(session.snapshot().workbook.document().pivotTables).toEqual(before.pivotTables);
  const after = session.snapshot().workbook.document();
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  const fresh = {...command, expectedRevision: session.snapshot().workbook.revision};
  expect(await session.execute({...fresh, sheetId: "sheet-2"})).toMatchObject({status: "rejected", code: "staleSlicer"});
  session.beginEdit("draft"); expect(await session.execute(fresh)).toMatchObject({status: "rejected", code: "editing"});
  session.cancelEdit(); session.dispose();
});

it("allows placement on a protected report connection but respects the object owner's protection", async () => {
  const session = await fixture();
  await session.execute({kind: "sheet.protect", sheetId: "sheet-2", definition: {permissions: {...defaults, pivotTables: false}}});
  const model = getWorkbookSlicerReadModel(session.snapshot(), "object-1")!;
  expect(model.enabled).toBe(false); expect(model.anchorTarget).not.toBeNull();
  const command = {...model.anchorTarget!, anchor: {...model.object.anchor, width: 250}};
  expect((await session.execute(command)).status).toBe("committed");
  await session.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...defaults, editObjects: false}}});
  expect(getWorkbookSlicerReadModel(session.snapshot(), "object-1")!.anchorTarget).toBeNull();
  expect(await session.execute({...command, expectedRevision: session.snapshot().workbook.revision})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  session.dispose();
});
