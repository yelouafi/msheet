import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", sourceId = "pivot-source-1", region = "sales-source:field:1", sales = "sales-source:field:2";
it("updates the original shared source and both reports atomically after rejecting invalid fields and overlap", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  const commit = async (command: WorkbookCommand) => {
    const outcome = await runtime.execute(command); expect(outcome.status).toBe("committed");
    if (outcome.status !== "committed") throw Error("Expected commit"); return outcome;
  };
  const source = (lastRow: number, lastCol = 1) => ({kind: "range" as const, sheetId,
    range: {start: {row: 0, col: 0}, end: {row: lastRow, col: lastCol}}, fieldIds: lastCol ? [region, sales] : [region]});
  const edit = (lastRow: number, lastCol = 1): WorkbookCommand => ({kind: "pivot.setSources", updates: [{sourceId, source: source(lastRow, lastCol)}]});
  const total = (id: string) => runtime.snapshot().cell(sheetId, runtime.snapshot().pivotEditor(id)!.retained!.range!.end)?.value;
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    for (const [row, summarizeBy, name] of [[5, "sum", "Sum Pivot"], [9, "count", "Count Pivot"]] as const)
      await commit({kind: "pivot.create", name, sheetId, anchor: {row, col: 0}, source: summarizeBy === "sum" ? source(2) : {kind: "existing", sourceId},
        definition: {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: `sales-${summarizeBy}`, sourceFieldId: sales, caption: summarizeBy === "sum" ? "Sum of Sales" : "Count of Sales", summarizeBy}]}});
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    expect(await runtime.execute(edit(2, 0))).toMatchObject({status: "rejected", code: "unknownField"}); stop();
    expect(notify).not.toHaveBeenCalled(); expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document().pivotSources[sourceId].kind).toBe("range");
    for (const id of ["pivot-1", "pivot-2"]) expect(runtime.snapshot().pivotEditor(id)?.retained?.resultRevision).toBe(1);
    await commit({kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "East"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 3, col: 1, input: "5"}]});
    const beforeOverlap = runtime.snapshot(), overlap = await runtime.execute(edit(3));
    expect(overlap).toMatchObject({status: "rejected", code: "pivotCollision", pivotTableId: "pivot-1",
      blocking: {kind: "pivot", id: "pivot-2", sheetId, bounds: {topLeft: {row: 9, col: 0}, bottomRight: {row: 13, col: 1}}}});
    expect(runtime.snapshot()).toBe(beforeOverlap);
    for (const id of ["pivot-1", "pivot-2"]) expect(runtime.snapshot().pivotEditor(id)?.retained?.resultRevision).toBe(1);
    expect(total("pivot-1")).toEqual({kind: "number", value: 30}); expect(total("pivot-2")).toEqual({kind: "number", value: 2});
    await commit({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-2", sheetId, anchor: {row: 10, col: 0}}]});
    const beforeUpdate = runtime.snapshot(), publish = vi.fn(), stopUpdate = runtime.subscribe(publish);
    const updated = await commit(edit(3)); stopUpdate(); expect(publish).toHaveBeenCalledOnce();
    expect(runtime.snapshot().document().pivotSources[sourceId]).toMatchObject({revision: 2, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}});
    expect(runtime.snapshot().pivotReports().map(report => [report.name, runtime.snapshot().pivotEditor(report.id)?.retained?.resultRevision])).toEqual([["Sum Pivot", 2], ["Count Pivot", 2]]);
    expect(total("pivot-1")).toEqual({kind: "number", value: 35}); expect(total("pivot-2")).toEqual({kind: "number", value: 3});
    const after = runtime.snapshot();
    expect((await runtime.restore(updated.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(beforeUpdate.document());
    expect((await runtime.restore(updated.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {}); expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error("Expected reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(after.document()); for (const id of ["pivot-1", "pivot-2"]) expect(loaded.runtime.snapshot().pivotEditor(id)).toEqual(after.pivotEditor(id));}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
