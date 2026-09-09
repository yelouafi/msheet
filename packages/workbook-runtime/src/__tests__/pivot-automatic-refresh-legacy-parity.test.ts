import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", sourceId = "pivot-source-1", region = "sales-source:field:1", sales = "sales-source:field:2";
const definition = {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum" as const}]};
const source = (refreshPolicy: "manual" | "onSourceChange", col = 0) => ({kind: "range" as const, sheetId, range: {start: {row: 0, col}, end: {row: 2, col: col + 1}}, fieldIds: [region, sales], refreshPolicy});
const total = (runtime: ReturnType<typeof createWorkbookRuntime>, id = "pivot-1") => runtime.snapshot().cell(sheetId, runtime.snapshot().pivotEditor(id)!.retained!.range!.end)?.value;
async function commit(runtime: ReturnType<typeof createWorkbookRuntime>, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error("Expected commit"); return result;
}
async function history(runtime: ReturnType<typeof createWorkbookRuntime>, before: ReturnType<typeof runtime.snapshot>, outcome: Awaited<ReturnType<typeof commit>>) {
  const after = runtime.snapshot();
  expect((await runtime.restore(outcome.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(outcome.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {}); expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error("Expected reload");
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document()); for (const report of after.pivotReports()) expect(total(loaded.runtime, report.id)).toEqual(total(runtime, report.id));}
  finally {loaded.runtime.dispose();}
}
it("refreshes the original shared reports through manual and automatic policy transitions", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    for (const [row, name] of [[5, "First Sales"], [10, "Second Sales"]] as const)
      await commit(runtime, {kind: "pivot.create", name, sheetId, anchor: {row, col: 0}, definition, source: row === 5 ? source("manual") : {kind: "existing", sourceId}});
    expect(runtime.snapshot().document().pivotSources[sourceId]).toMatchObject({refreshPolicy: "manual", revision: 1});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "15"}]});
    for (const id of ["pivot-1", "pivot-2"]) expect(total(runtime, id)).toEqual({kind: "number", value: 30});
    const before = runtime.snapshot(), refreshed = await commit(runtime, {kind: "pivot.refresh", pivotIds: before.pivotReports().map(report => report.id)});
    expect(runtime.snapshot().document().pivotSources[sourceId].revision).toBe(2);
    for (const id of ["pivot-1", "pivot-2"]) {expect(total(runtime, id)).toEqual({kind: "number", value: 35}); expect(runtime.snapshot().pivotEditor(id)?.retained?.resultRevision).toBe(2);}
    await history(runtime, before, refreshed);
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "25"}]}); expect(total(runtime)).toEqual({kind: "number", value: 35});
    const policyBefore = runtime.snapshot(), policy = await commit(runtime, {kind: "pivot.setSources", updates: [{sourceId, source: source("onSourceChange")}]});
    expect(runtime.snapshot().document().pivotSources[sourceId]).toMatchObject({revision: 3, refreshPolicy: "onSourceChange"});
    for (const id of ["pivot-1", "pivot-2"]) expect(total(runtime, id)).toEqual({kind: "number", value: 40});
    await history(runtime, policyBefore, policy);
    const editBefore = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    const edited = await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "17"}]}); stop(); expect(notify).toHaveBeenCalledOnce();
    expect(runtime.snapshot().document().pivotSources[sourceId]).toMatchObject({revision: 4, refreshPolicy: "onSourceChange"});
    for (const id of ["pivot-1", "pivot-2"]) {expect(total(runtime, id)).toEqual({kind: "number", value: 42}); expect(runtime.snapshot().pivotEditor(id)?.retained?.resultRevision).toBe(4);}
    await history(runtime, editBefore, edited);
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 20, col: 5, input: "unrelated"}]});
    expect(runtime.snapshot().document().pivotSources[sourceId].revision).toBe(4); expect(runtime.snapshot().pivotEditor("pivot-1")?.retained?.resultRevision).toBe(4);
    await commit(runtime, {kind: "pivot.setSources", updates: [{sourceId, source: source("manual")}]});
    expect(runtime.snapshot().document().pivotSources[sourceId]).toMatchObject({revision: 4, refreshPolicy: "manual"});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "50"}]}); expect(total(runtime)).toEqual({kind: "number", value: 42});
  } finally {runtime.dispose();}
});
it("refreshes the original formula-backed source after duplicate removal changes referenced values", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "10"}, {row: 1, col: 0, input: "10"}, {row: 2, col: 0, input: "20"},
      {row: 0, col: 3, input: "Region"}, {row: 0, col: 4, input: "Sales"}, {row: 1, col: 3, input: "North"}, {row: 1, col: 4, input: "=A2"}, {row: 2, col: 3, input: "South"}, {row: 2, col: 4, input: "=A3"},
    ]});
    await commit(runtime, {kind: "pivot.create", name: "Formula Sales", sheetId, anchor: {row: 5, col: 0}, source: source("manual", 3), definition});
    expect(total(runtime)).toEqual({kind: "number", value: 30});
    await commit(runtime, {kind: "pivot.setSources", updates: [{sourceId, source: source("onSourceChange", 3)}]});
    expect(runtime.snapshot().document().pivotSources[sourceId]).toMatchObject({refreshPolicy: "onSourceChange", revision: 1});
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    const removed = await commit(runtime, {kind: "range.removeDuplicates", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, columnIndexes: [0], hasHeaders: false}); stop();
    expect(removed.duplicateRemovals?.[0]).toMatchObject({removedRowCount: 1, uniqueRowCount: 2}); expect(notify).toHaveBeenCalledOnce();
    expect(runtime.snapshot().document().pivotSources[sourceId].revision).toBe(2); expect(total(runtime)).toEqual({kind: "number", value: 20});
    await history(runtime, before, removed);
  } finally {runtime.dispose();}
});
