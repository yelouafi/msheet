import {expect, it, vi} from "vitest";
import {synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sourceSheet = "sheet-1", reportSheet = "sheet-2";
const definition = {rowFieldIds: [], columnFieldIds: [], filters: [],
  measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
const updatedDefinition = {...definition, grandTotalMode: "off" as const};
function host() {
  const state = {hold: false, calls: 0, releases: [] as (() => void)[]};
  const executor: PivotComputationExecutor = {execute(input, options) {
    state.calls++;
    const execution = synchronousPivotComputationExecutor.execute(input, options);
    if (!state.hold) return execution;
    const gate = new Promise<void>(resolve => state.releases.push(resolve));
    return {result: Promise.all([execution.result, gate]).then(([output]) => output),
      get allocatedCells() {return execution.allocatedCells;}, cancel: () => execution.cancel()};
  }};
  return {state, executor};
}
async function setup(withExecutor = true, refreshPolicy: "manual" | "onSourceChange" = "manual") {
  const {state, executor} = host();
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, ...(withExecutor ? {pivotComputationExecutor: executor} : {})}, () => {});
  for (const command of [
    {kind: "sheet.create", name: "Reports"},
    {kind: "cells.write", sheetId: sourceSheet, writes: [
      {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"},
    ]},
    {kind: "pivot.create", name: "First", sheetId: reportSheet, anchor: {row: 0, col: 0}, definition,
      source: {kind: "range", sheetId: sourceSheet, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy}},
    {kind: "pivot.create", name: "Second", sheetId: reportSheet, anchor: {row: 8, col: 0}, definition,
      source: {kind: "existing", sourceId: "pivot-source-1"}},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  return {runtime, state};
}
const edit = (pivotId: string): WorkbookCommand => ({kind: "pivot.setDefinitions", updates: [{pivotId, definition: updatedDefinition}]});
async function assertHistory(runtime: WorkbookRuntime, result: Awaited<ReturnType<WorkbookRuntime["execute"]>>) {
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(result.status);
  const after = runtime.snapshot().document(), before = result.commit.before.document();
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.status);
  expect(loaded.runtime.snapshot().document()).toEqual(after);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
}
it.each([false, true])("uses retained manual source data for definition edits with executor=%s", async withExecutor => {
  const {runtime} = await setup(withExecutor);
  const before = runtime.snapshot().document().results.pivots["pivot-1"];
  expect((await runtime.execute({kind: "cells.write", sheetId: sourceSheet, writes: [{row: 1, col: 0, input: "33"}]})).status).toBe("committed");
  await assertHistory(runtime, await runtime.execute(edit("pivot-1")));
  const after = runtime.snapshot().document().results.pivots["pivot-1"];
  expect(after.sourceSnapshot).toEqual(before.sourceSnapshot);
  expect(runtime.snapshot().cell(reportSheet, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 10});
  expect(after.sourceRevision).toBe(before.sourceRevision);
  expect(after.resultRevision).toBe(before.resultRevision + 1);
  expect(runtime.snapshot().cell(sourceSheet, {row: 1, col: 0})?.input).toBe("33");
  expect(runtime.snapshot().pivotEditor("pivot-1")?.report.definition.grandTotalMode).toBe("off");
  runtime.dispose();
});
it("commits independent concurrent definition edits without losing either result", async () => {
  const {runtime, state} = await setup(); state.hold = true;
  const first = runtime.execute(edit("pivot-1")), second = runtime.execute({kind: "pivot.setDefinitions",
    updates: [{pivotId: "pivot-2", definition: {...definition, measures: [{...definition.measures[0], summarizeBy: "average"}]}}]});
  await vi.waitFor(() => expect(state.releases).toHaveLength(2));
  const calls = state.calls; state.hold = false;
  state.releases[0](); const firstResult = await first;
  expect(firstResult.status).toBe("committed");
  const beforeSecond = runtime.snapshot();
  state.releases[1](); const secondResult = await second;
  expect(secondResult.status).toBe("committed");
  if (secondResult.status !== "committed") throw Error(secondResult.status);
  expect(secondResult.commit.before).toBe(beforeSecond); expect(state.calls).toBe(calls);
  expect(runtime.snapshot().pivotEditor("pivot-1")?.report.definition.grandTotalMode).toBe("off");
  expect(runtime.snapshot().pivotEditor("pivot-2")?.report.definition.measures[0].summarizeBy).toBe("average");
  expect(runtime.snapshot().cell(reportSheet, {row: 9, col: 1})?.value).toEqual({kind: "number", value: 5});
  await assertHistory(runtime, secondResult); runtime.dispose();
});
it("keeps pending definition edits on their published source while live cells change", async () => {
  const {runtime, state} = await setup(), before = runtime.snapshot().document().results.pivots["pivot-1"];
  state.hold = true; const pending = runtime.execute(edit("pivot-1"));
  await vi.waitFor(() => expect(state.releases).toHaveLength(1));
  expect((await runtime.execute({kind: "cells.write", sheetId: sourceSheet, writes: [{row: 1, col: 0, input: "33"}]})).status).toBe("committed");
  const afterEdit = runtime.snapshot(), calls = state.calls; state.hold = false; state.releases[0]();
  const result = await pending;
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw Error(result.status);
  expect(result.commit.before).toBe(afterEdit); expect(state.calls).toBe(calls);
  expect(runtime.snapshot().document().results.pivots["pivot-1"].sourceSnapshot).toEqual(before.sourceSnapshot);
  expect(runtime.snapshot().document().results.pivots["pivot-1"].sourceRevision).toBe(before.sourceRevision);
  expect(runtime.snapshot().cell(sourceSheet, {row: 1, col: 0})?.input).toBe("33");
  await assertHistory(runtime, result); runtime.dispose();
});

it.each(["same-definition", "refresh", "delete", "locale"] as const)("rejects a pending definition after a conflicting %s change", async kind => {
  const {runtime, state} = await setup(), original = runtime.snapshot().document();
  state.hold = true; const pending = runtime.execute(edit("pivot-1"));
  await vi.waitFor(() => expect(state.releases).toHaveLength(1));
  state.hold = false;
  const command: WorkbookCommand = kind === "same-definition"
    ? {kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition, rowFieldIds: ["amount"]}}]}
    : kind === "refresh" ? {kind: "pivot.refresh", pivotIds: ["pivot-1"]}
    : kind === "delete" ? {kind: "pivot.delete", pivotIds: ["pivot-1"]}
    : {kind: "workbook.setSettings", settings: {locale: "fr-FR"}};
  expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot(); state.releases[0]();
  expect(await pending).toMatchObject({status: "rejected", code: "stale"});
  expect(runtime.snapshot()).toBe(before);
  if (kind === "locale") {
    expect(before.document().pivotTables["pivot-1"]).toEqual(original.pivotTables["pivot-1"]);
    expect(before.document().results.pivots["pivot-1"]).toEqual(original.results.pivots["pivot-1"]);
  }
  runtime.dispose();
});

it.each(["rename", "move"] as const)("preserves a target %s while completing a definition edit", async kind => {
  const {runtime, state} = await setup();
  state.hold = true; const pending = runtime.execute(edit("pivot-1"));
  await vi.waitFor(() => expect(state.releases).toHaveLength(1));
  const command: WorkbookCommand = kind === "rename" ? {kind: "pivot.rename", pivotId: "pivot-1", name: "Renamed"}
    : {kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: reportSheet, anchor: {row: 15, col: 3}}]};
  expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot().document().pivotTables["pivot-1"];
  state.hold = false; state.releases[0](); await assertHistory(runtime, await pending);
  expect(runtime.snapshot().document().pivotTables["pivot-1"]).toMatchObject({name: before.name, sheetId: before.sheetId, anchor: before.anchor});
  runtime.dispose();
});

it.each([false, true])("keeps manual captures through source-writing batches unless explicitly refreshed=%s", async refresh => {
  const {runtime} = await setup(), before = runtime.snapshot().document().results.pivots["pivot-1"];
  const commands: Exclude<WorkbookCommand, {kind: "workbook.batch"}>[] = [
    {kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: updatedDefinition}]},
    {kind: "cells.write", sheetId: sourceSheet, writes: [{row: 1, col: 0, input: "33"}]},
  ];
  if (refresh) commands.push({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  await assertHistory(runtime, await runtime.execute({kind: "workbook.batch", commands}));
  const after = runtime.snapshot().document().results.pivots["pivot-1"];
  expect(after.sourceSnapshot.records[0].amount).toEqual({kind: "number", value: refresh ? 33 : 3});
  expect(after.sourceRevision).toBe(before.sourceRevision + (refresh ? 1 : 0));
  expect(after.resultRevision).toBe(before.resultRevision + 1);
  runtime.dispose();
});

it("rechecks current placement before publishing an expanded definition", async () => {
  const {runtime, state} = await setup(); state.hold = true;
  const pending = runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition, rowFieldIds: ["amount"]}}]});
  await vi.waitFor(() => expect(state.releases).toHaveLength(1));
  expect((await runtime.execute({kind: "cells.write", sheetId: reportSheet, writes: [{row: 2, col: 0, input: "Occupied"}]})).status).toBe("committed");
  const before = runtime.snapshot(); state.hold = false; state.releases[0]();
  const result = await pending;
  expect(result.status).toBe("rejected");
  if (result.status !== "rejected") throw Error(result.status);
  expect(result.code).not.toBe("stale");
  expect(runtime.snapshot()).toBe(before);
  runtime.dispose();
});

it("retains each manual report's own source revision when siblings share a source", async () => {
  const {runtime} = await setup();
  expect((await runtime.execute({kind: "cells.write", sheetId: sourceSheet, writes: [{row: 1, col: 0, input: "33"}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-2"]})).status).toBe("committed");
  const before = runtime.snapshot().document().results.pivots;
  expect(before["pivot-1"].sourceRevision).not.toBe(before["pivot-2"].sourceRevision);
  await assertHistory(runtime, await runtime.execute({kind: "pivot.setDefinitions", updates: [
    {pivotId: "pivot-1", definition: updatedDefinition}, {pivotId: "pivot-2", definition: updatedDefinition},
  ]}));
  for (const id of ["pivot-1", "pivot-2"]) expect(runtime.snapshot().document().results.pivots[id].sourceSnapshot).toEqual(before[id].sourceSnapshot);
  expect(runtime.snapshot().cell(reportSheet, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 10});
  expect(runtime.snapshot().cell(reportSheet, {row: 9, col: 1})?.value).toEqual({kind: "number", value: 40});
  runtime.dispose();
});

it("publishes the new definition and result together only after computation completes", async () => {
  const {runtime, state} = await setup(), before = runtime.snapshot();
  let publications = 0; runtime.subscribe(() => publications++);
  state.hold = true; const pending = runtime.execute(edit("pivot-1"));
  await vi.waitFor(() => expect(state.releases).toHaveLength(1));
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  state.hold = false; state.releases[0](); const result = await pending;
  expect(result.status).toBe("committed"); expect(publications).toBe(1);
  expect(runtime.snapshot().pivotEditor("pivot-1")?.report.definition.grandTotalMode).toBe("off");
  expect(runtime.snapshot().document().results.pivots["pivot-1"].resultRevision).toBe(before.document().results.pivots["pivot-1"].resultRevision + 1);
  await assertHistory(runtime, result); runtime.dispose();
});

it.each(["value", "header", "kind"] as const)("revalidates pending definitions across automatic source %s updates", async change => {
  const {runtime, state} = await setup(true, "onSourceChange");
  let pending: ReturnType<typeof runtime.execute> | undefined;
  try {
    state.hold = true;
    pending = runtime.execute(edit("pivot-1"));
    await vi.waitFor(() => expect(state.releases).toHaveLength(1));
    state.hold = false;
    expect(await runtime.execute({kind: "cells.write", sheetId: sourceSheet, writes: [
      change === "header" ? {row: 0, col: 0, input: "Renamed"}
        : {row: 1, col: 0, input: change === "kind" ? "text" : "33"},
    ]})).toMatchObject({status: "committed"});
    const refreshed = runtime.snapshot();
    state.releases[0]();
    const outcome = await pending;
    if (change !== "value") {
      expect(outcome).toMatchObject({status: "rejected", code: "stale"});
      expect(runtime.snapshot()).toBe(refreshed);
    } else {
      expect(outcome).toMatchObject({status: "committed"});
      if (outcome.status !== "committed") throw Error(outcome.status);
      expect(outcome.commit.before).toBe(refreshed);
      const result = runtime.snapshot().document().results.pivots["pivot-1"];
      expect(result.sourceSnapshot).toEqual(refreshed.document().results.pivots["pivot-1"].sourceSnapshot);
      expect(result.sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 33});
      expect(runtime.snapshot().cell(reportSheet, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 40});
      expect(runtime.snapshot().pivotEditor("pivot-1")?.report.definition.grandTotalMode).toBe("off");
      await assertHistory(runtime, outcome);
    }
  } finally {state.hold = false; state.releases.forEach(release => release()); runtime.cancelPendingCommands(); await pending; runtime.dispose();}
});
