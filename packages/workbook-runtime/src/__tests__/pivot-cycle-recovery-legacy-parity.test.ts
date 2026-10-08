import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", pivotId = "pivot-1", sourceId = "pivot-source-1", region = "sales-source:field:1", sales = "sales-source:field:2";
const create: Extract<WorkbookCommand, {kind: "pivot.create"}> = {kind: "pivot.create", name: "PivotTable1", sheetId, anchor: {row: 5, col: 0},
  source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]},
  definition: {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum"}]}};
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
  return runtime;
}
const total = (runtime: ReturnType<typeof createWorkbookRuntime>) => runtime.snapshot().cell(sheetId, runtime.snapshot().pivotEditor(pivotId)!.retained!.range!.end)?.value;
it("rejects the original formula-Pivot cycle and recovers retained reports through move then refresh", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute(create)).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "=B9+1"}]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 31});
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    for (let attempt = 0; attempt < 3; attempt++) {
      expect(await runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId]})).toMatchObject({status: "rejected", code: "pivotDependencyCycle"});
      expect(runtime.snapshot()).toBe(before); expect(total(runtime)).toEqual({kind: "number", value: 30});
      expect(runtime.snapshot().pivotEditor(pivotId)?.retained).toMatchObject({sourceRevision: 1, resultRevision: 1});
      expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 31});
    }
    stop(); expect(notify).not.toHaveBeenCalled();
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(before.document())), {}, () => {}); expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error("Expected captured report reload");
    try {
      // Native documents retain manual captures instead of rebuilding and
      // quarantining them from current source inputs on load.
      expect(loaded.runtime.snapshot().document()).toEqual(before.document());
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 5, col: 0})?.value).toBe("Region");
      expect(total(loaded.runtime)).toEqual({kind: "number", value: 30});
      expect(await loaded.runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId]})).toMatchObject({status: "rejected", code: "pivotDependencyCycle"});
      expect((await loaded.runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId, sheetId, anchor: {row: 5, col: 0}}]})).status).toBe("unchanged");
    } finally {loaded.runtime.dispose();}
    const moved = await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId, sheetId, anchor: {row: 10, col: 0}}]});
    expect(moved.status).toBe("committed");
    expect(runtime.snapshot().pivotEditor(pivotId)).toMatchObject({report: {anchor: {row: 10, col: 0}}, retained: {sourceRevision: 1, resultRevision: 1}});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})).toBeUndefined(); expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})?.value).toBe("Region");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 1}); expect(total(runtime)).toEqual({kind: "number", value: 30});
    expect(runtime.snapshot().document().pivotSources[sourceId].revision).toBe(3);
    const beforeRefresh = runtime.snapshot(), refreshed = await runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId]}); expect(refreshed.status).toBe("committed");
    expect(runtime.snapshot().pivotEditor(pivotId)?.retained).toMatchObject({sourceRevision: 3, resultRevision: 2}); expect(total(runtime)).toEqual({kind: "number", value: 21});
    const after = runtime.snapshot();
    if (refreshed.status !== "committed") throw Error("Expected recovery refresh");
    expect((await runtime.restore(refreshed.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(beforeRefresh.document());
    expect((await runtime.restore(refreshed.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
  const fresh = await fixture();
  try {
    expect((await fresh.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "=B9+1"}]})).status).toBe("committed");
    const before = fresh.snapshot();
    expect(await fresh.execute(create)).toMatchObject({status: "rejected", code: "pivotDependencyCycle"});
    expect(fresh.snapshot()).toBe(before); expect(fresh.snapshot().document().pivotTables).toEqual({});
  } finally {fresh.dispose();}
});
