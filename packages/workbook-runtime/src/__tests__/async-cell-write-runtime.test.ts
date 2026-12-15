import {expect, it, vi} from "vitest";
import {synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import type {WorkbookCommand} from "../commands";

async function fixture() {
  const host = {hold: false, consumeBudget: false, calls: 0, releases: [] as (() => void)[]};
  const executor: PivotComputationExecutor = {execute(input, options) {
    host.calls++;
    const execution = synchronousPivotComputationExecutor.execute(input, options);
    const reserved = host.consumeBudget ? (options?.allocationLimit ?? 0) - 5_000 : undefined;
    const gate = host.hold ? new Promise<void>(resolve => host.releases.push(resolve)) : Promise.resolve();
    return {result: Promise.all([execution.result, gate]).then(([output]) => output),
      get allocatedCells() {return reserved ?? execution.allocatedCells;}, cancel() {execution.cancel();}};
  }};
  const runtime = createWorkbookRuntime({rows: 20, cols: 12, pivotComputationExecutor: executor}, error => {throw error;});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "onSourceChange"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
  return {runtime, host};
}
const write = (expectedRevision?: number): WorkbookCommand => ({kind: "cells.write", sheetId: "sheet-1", expectedRevision,
  writes: [{row: 1, col: 0, input: "30"}]});

it("re-prepares a revision-checked edit after calculation-only publication with exact history and reload", async () => {
  const {runtime, host} = await fixture(), before = runtime.snapshot();
  host.hold = true;
  const ticket = runtime.submit(write(before.revision));
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  expect((await runtime.execute({kind: "workbook.recalculate", mode: "all"})).status).toBe("committed");
  const afterRecalculation = runtime.snapshot();
  host.hold = false; host.releases[0]();
  const result = await ticket.result;
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw Error(result.status);
  expect(result.commit.origin).toEqual({kind: "command", identity: ticket.identity});
  expect(result.commit.before).toBe(afterRecalculation);
  expect(host.calls).toBe(2);
  const after = runtime.snapshot().document();
  expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.input).toBe("30");
  expect(runtime.snapshot().cells("sheet-2", {start: {row: 0, col: 0}, end: {row: 4, col: 4}}).map(entry => entry.cell.value)).toContainEqual({kind: "number", value: 30});
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(afterRecalculation.document());
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  expect(before.cell("sheet-1", {row: 1, col: 0})?.input).toBe("3");
  runtime.dispose();
});

it.each([
  {kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false},
  {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 8, col: 0, input: "Other edit"}]},
  {kind: "workbook.setSettings", settings: {locale: "fr-FR"}},
  {kind: "sheet.rename", sheetId: "sheet-1", name: "Renamed"},
] satisfies WorkbookCommand[])("retains intervening authored state instead of replaying over $kind", async command => {
  const {runtime, host} = await fixture();
  host.hold = true;
  const pending = runtime.execute(write());
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  host.hold = false;
  expect((await runtime.execute(command)).status).toBe("committed");
  const after = runtime.snapshot();
  host.releases[0]();
  expect(await pending).toMatchObject({status: "rejected", code: "stale"});
  expect(runtime.snapshot()).toBe(after);
  expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.input).toBe("3");
  runtime.dispose();
});

it("gives the restarted cell edit's Pivot calculation its own allowance, so it still commits and reloads", async () => {
  const {runtime, host} = await fixture();
  host.hold = true; host.consumeBudget = true;
  const pending = runtime.execute(write());
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  await runtime.execute({kind: "workbook.recalculate", mode: "all"});
  host.hold = false; host.releases[0]();
  expect((await pending).status).toBe("committed");
  expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.input).toBe("30");
  expect(loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, error => {throw error;}).status).toBe("loaded");
  runtime.dispose();
});

it("rejects an already stale expected revision before any worker starts", async () => {
  const {runtime, host} = await fixture(), before = runtime.snapshot();
  expect(await runtime.execute(write(before.revision - 1))).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(host.calls).toBe(1); expect(runtime.snapshot()).toBe(before);
  runtime.dispose();
});
