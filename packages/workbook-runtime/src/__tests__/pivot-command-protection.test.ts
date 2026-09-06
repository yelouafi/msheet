import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand } from "../index";
const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
const source = {kind: "range" as const, sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual" as const};
async function fixture(allowed = false, shared = false) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 15}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, source, definition})).status).toBe("committed");
  if (shared) expect((await runtime.execute({kind: "pivot.create", name: "Other", sheetId: "sheet-3", anchor: {row: 0, col: 0},
    source: {kind: "existing", sourceId: "pivot-source-1"}, definition})).status).toBe("committed");
  const doc = JSON.parse(JSON.stringify(runtime.snapshot().document())); doc.sheets["sheet-2"].protection = {permissions: {...defaults, pivotTables: allowed}};
  const loaded = loadWorkbookRuntime(doc, {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected protected load");
  return loaded.runtime;
}

it("rejects explicit Pivot mutations on a protected owner without publishing", async () => {
  const runtime = await fixture(), before = runtime.snapshot();
  const commands: SingleWorkbookCommand[] = [
    {kind: "pivot.rename", pivotId: "pivot-1", name: "Renamed"},
    {kind: "pivot.refresh", pivotIds: ["pivot-1"]}, {kind: "pivot.delete", pivotIds: ["pivot-1"]},
    {kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition}]},
    {kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-3", anchor: {row: 0, col: 0}}]},
    {kind: "pivot.create", name: "New", sheetId: "sheet-2", anchor: {row: 8, col: 0}, source, definition},
  ];
  for (const command of commands) {
    expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  }
});

it("checks the destination when moving an unprotected Pivot and checks all shared-source owners", async () => {
  const runtime = await fixture(false, true), before = runtime.snapshot();
  expect((await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-2", sheetId: "sheet-2", anchor: {row: 8, col: 0}}]})).status).toBe("rejected");
  expect(await runtime.execute({kind: "pivot.setSources", updates: [{sourceId: "pivot-source-1", source: {...source, refreshPolicy: "onSourceChange"}}]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "pivot.rename", pivotId: "pivot-2", name: "Allowed"})).status).toBe("committed");
});

it("permits Pivot operations with the permission and retains exact history", async () => {
  const runtime = await fixture(true), before = runtime.snapshot();
  const outcome = await runtime.execute({kind: "pivot.rename", pivotId: "pivot-1", name: "Allowed"});
  expect(outcome.status).toBe("committed");
  if (outcome.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-2", anchor: {row: 8, col: 0}}]})).status).toBe("committed");
});

it("rolls back an earlier allowed command when a later Pivot operation is denied", async () => {
  const runtime = await fixture(), before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "99"}]},
    {kind: "pivot.refresh", pivotIds: ["pivot-1"]},
  ]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
});
