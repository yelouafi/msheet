import {expect, it, vi} from "vitest";
import {synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {createWorkbookSession} from "../workbook-session";

const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
async function fixture() {
  const host = {hold: false, calls: 0, cancellations: 0, releases: [] as (() => void)[]};
  const executor: PivotComputationExecutor = {execute(input, options) {
    host.calls++;
    const execution = synchronousPivotComputationExecutor.execute(input, options);
    const gate = host.hold ? new Promise<void>(resolve => host.releases.push(resolve)) : Promise.resolve();
    return {result: Promise.all([execution.result, gate]).then(([output]) => output),
      get allocatedCells() {return execution.allocatedCells;}, cancel() {host.cancellations++; execution.cancel();}};
  }};
  const session = createWorkbookSession({rows: 20, cols: 12, pivotComputationExecutor: executor}, error => {throw error;});
  await session.execute({kind: "sheet.create", name: "Report"});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"},
    {row: 0, col: 2, input: "Amount"}, {row: 1, col: 2, input: "5"},
  ]});
  await session.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, definition,
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}});
  await session.clearHistory();
  return {session, host};
}

it.each(["pivot.refresh", "session.refreshPivot"] as const)("allows edits during %s and restores actual publication order", async kind => {
  const {session, host} = await fixture();
  const before = session.snapshot();
  host.hold = true;
  const pending = session.execute(kind === "pivot.refresh" ? {kind, pivotIds: ["pivot-1"]}
    : {kind, pivotId: "pivot-1", sheetId: "sheet-2", expectedRevision: before.workbook.revision});
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  expect((await session.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false})).status).toBe("committed");
  const afterEdit = session.snapshot();
  expect(afterEdit.pendingCommandCount).toBe(1);
  expect(afterEdit.history.undoDepth).toBe(1);
  await session.selectCell("sheet-1", {row: 8, col: 3});
  host.hold = false; host.releases[0]();
  expect((await pending).status).toBe("committed");
  const after = session.snapshot();
  expect(after.selection.activeCell).toEqual({row: 8, col: 3});
  expect(after.history.undoDepth).toBe(2);
  expect(after.pendingCommandCount).toBe(0);
  expect(host.calls).toBe(2);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(afterEdit.workbook.document());
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo(); await session.redo();
  expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  session.dispose();
});

it("undo cancels a held refresh and restores the foreground edit without waiting for its worker", async () => {
  const {session, host} = await fixture(), before = session.snapshot();
  host.hold = true;
  const pending = session.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  await session.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false});
  expect((await session.undo())?.status).toBe("committed");
  expect(await pending).toMatchObject({status: "rejected", code: "canceled"});
  expect(host.cancellations).toBe(1);
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  host.releases[0](); await Promise.resolve();
  expect(session.snapshot().pendingCommandCount).toBe(0);
  expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 1});
  session.dispose();
});

it("does not complete a foreground editor draft when another command's background refresh publishes", async () => {
  const {session, host} = await fixture();
  await session.execute({kind: "pivot.create", name: "Automatic", sheetId: "sheet-2", anchor: {row: 8, col: 0}, definition,
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 2}, end: {row: 1, col: 2}}, fieldIds: ["amount"], refreshPolicy: "onSourceChange"}});
  host.hold = true;
  const refresh = session.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  await session.selectCell("sheet-1", {row: 1, col: 2}); session.beginEdit(); session.setEditInput("30");
  const edit = session.commitEdit();
  await vi.waitFor(() => expect(host.releases).toHaveLength(2));
  const draft = session.snapshot().editing;
  expect(draft).not.toBeNull();
  host.releases[0]();
  expect((await refresh).status).toBe("committed");
  expect(session.snapshot().editing).toEqual(draft);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 2})?.input).toBe("5");
  host.hold = false; host.releases[1]();
  expect(await edit).toMatchObject({status: "committed"});
  expect(session.snapshot().editing).toBeNull();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 2})?.input).toBe("30");
  expect(host.calls).toBe(4); // Two creations, refresh, and edit; retry reuses validated computation.
  session.dispose();
});

it.each(["pivot.setDefinitions", "session.patchPivotPresentation"] as const)("allows live source edits during %s while retaining the manual capture", async kind => {
  const {session, host} = await fixture(), before = session.snapshot();
  host.hold = true;
  const pending = session.execute(kind === "pivot.setDefinitions"
    ? {kind, updates: [{pivotId: "pivot-1", definition: {...definition, grandTotalMode: "off"}}]}
    : {kind, pivotId: "pivot-1", sheetId: "sheet-2", expectedRevision: before.workbook.revision, patch: {grandTotalMode: "off"}});
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "33"}]})).status).toBe("committed");
  const afterEdit = session.snapshot();
  expect(afterEdit.pendingCommandCount).toBe(1); expect(afterEdit.history.undoDepth).toBe(1);
  await session.selectCell("sheet-1", {row: 8, col: 3});
  host.hold = false; host.releases[0](); expect((await pending).status).toBe("committed");
  const after = session.snapshot();
  expect(after.pendingCommandCount).toBe(0); expect(after.history.undoDepth).toBe(2);
  expect(after.selection.activeCell).toEqual({row: 8, col: 3});
  expect(after.workbook.cell("sheet-1", {row: 1, col: 0})?.input).toBe("33");
  expect(after.workbook.cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 10});
  expect(after.workbook.pivotEditor("pivot-1")?.report.definition.grandTotalMode).toBe("off");
  expect(host.calls).toBe(2);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(afterEdit.workbook.document());
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo(); await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  session.dispose();
});

it.each(["slicer.setSelection", "session.selectSlicerMembers"] as const)("allows foreground edits during %s with exact publication-order history", async kind => {
  const {session, host} = await fixture();
  await session.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1"]}}});
  await session.clearHistory(); const before = session.snapshot(); host.hold = true;
  const pending = session.execute(kind === "slicer.setSelection" ? {kind, objectId: "object-1", values: [{kind: "number", value: 3}]}
    : {kind, objectId: "object-1", sheetId: "sheet-1", expectedRevision: before.workbook.revision, selection: {kind: "replace", keys: ["number:3"]}});
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect((await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "33"}]})).status).toBe("committed");
  const afterEdit = session.snapshot(); expect(afterEdit.pendingCommandCount).toBe(1);
  host.hold = false; host.releases[0](); expect((await pending).status).toBe("committed");
  const after = session.snapshot(); expect(after.pendingCommandCount).toBe(0); expect(after.history.undoDepth).toBe(2);
  expect(after.workbook.cell("sheet-1", {row: 1, col: 0})?.input).toBe("33");
  expect(after.workbook.cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 3});
  expect(after.workbook.object("object-1")).toMatchObject({slicer: {selectedMemberKeys: ["number:3"]}});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(afterEdit.workbook.document());
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo(); await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  session.dispose();
});
