import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", pivotId = "pivot-1", region = "sales-source:field:1", sales = "sales-source:field:2";
it("preflights the original report resize and move while retaining its last valid placement", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  const commit = async (command: WorkbookCommand) => {
    const result = await runtime.execute(command); expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error("Expected commit"); return result;
  };
  const history = async (before: ReturnType<typeof runtime.snapshot>, outcome: Awaited<ReturnType<typeof commit>>) => {
    const after = runtime.snapshot();
    expect((await runtime.restore(outcome.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(outcome.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {}); expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error("Expected reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(after.document()); expect(loaded.runtime.snapshot().pivotEditor(pivotId)).toEqual(after.pivotEditor(pivotId));}
    finally {loaded.runtime.dispose();}
  };
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    const definition = {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum" as const}]};
    await commit({kind: "pivot.create", name: "PivotTable1", sheetId, anchor: {row: 5, col: 0}, definition,
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]}});
    await commit({kind: "cells.write", sheetId, writes: [{row: 5, col: 2, input: "Blocked"}]});
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    const expanded = {...definition, measures: [...definition.measures, {id: "sales-count", sourceFieldId: sales, caption: "Count of Sales", summarizeBy: "count" as const}]};
    const update = {kind: "pivot.setDefinitions" as const, updates: [{pivotId, definition: expanded}]};
    expect(await runtime.execute(update)).toMatchObject({status: "rejected", code: "pivotCollision", pivotTableId: pivotId,
      blocking: {kind: "cell", sheetId, bounds: {topLeft: {row: 5, col: 2}, bottomRight: {row: 5, col: 2}}}});
    stop(); expect(notify).not.toHaveBeenCalled(); expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().pivotEditor(pivotId)).toMatchObject({report: {anchor: {row: 5, col: 0}, definition}, retained: {resultRevision: 1, range: {start: {row: 5, col: 0}, end: {row: 8, col: 1}}}});
    await commit({kind: "cells.write", sheetId, writes: [{row: 5, col: 2, input: ""}]});
    const beforeExpand = runtime.snapshot(), resized = await commit(update);
    expect(runtime.snapshot().pivotEditor(pivotId)?.retained).toMatchObject({resultRevision: 2, sourceRevision: 1, range: {start: {row: 5, col: 0}, end: {row: 8, col: 2}}});
    await history(beforeExpand, resized);
    const beforeMove = runtime.snapshot();
    expect(await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId, sheetId, anchor: {row: 0, col: 0}}]})).toMatchObject({status: "rejected", code: "pivotCollision", pivotTableId: pivotId, blocking: {kind: "source", sheetId}});
    expect(runtime.snapshot()).toBe(beforeMove);
    const moved = await commit({kind: "pivot.setPlacements", updates: [{pivotId, sheetId, anchor: {row: 10, col: 2}}]});
    expect(runtime.snapshot().pivotEditor(pivotId)).toMatchObject({report: {anchor: {row: 10, col: 2}}, retained: {resultRevision: 2, range: {start: {row: 10, col: 2}, end: {row: 13, col: 4}}}});
    await history(beforeMove, moved);
  } finally {runtime.dispose();}
});
