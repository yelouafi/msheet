import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", pivotId = "pivot-1", region = "sales-source:field:1", sales = "sales-source:field:2";
it("preserves the original valid report through header and definition errors and recovers by refreshing", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  const commit = async (command: WorkbookCommand) => {
    const outcome = await runtime.execute(command); expect(outcome.status).toBe("committed");
    if (outcome.status !== "committed") throw Error("Expected commit"); return outcome;
  };
  const definition = {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum" as const}]};
  const retained = () => runtime.snapshot().pivotEditor(pivotId)!.retained!;
  const total = () => runtime.snapshot().cell(sheetId, retained().range!.end)?.value;
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit({kind: "pivot.create", name: "Sales Pivot", sheetId, anchor: {row: 5, col: 0}, definition,
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]}});
    const report = runtime.snapshot().document().pivotTables[pivotId];
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "Region"}]});
    const badHeader = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    expect(await runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId]})).toMatchObject({status: "rejected", code: "duplicateHeader"});
    expect(runtime.snapshot()).toBe(badHeader); expect(notify).not.toHaveBeenCalled(); stop();
    expect(retained()).toMatchObject({sourceRevision: 1, resultRevision: 1});
    expect(total()).toEqual({kind: "number", value: 30});
    expect(runtime.snapshot().document().pivotTables[pivotId]).toEqual(report);
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "Sales"}]});
    const before = runtime.snapshot(), afterRepairNotify = vi.fn(), stopRepair = runtime.subscribe(afterRepairNotify);
    expect(await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId, definition: {...definition, rowFieldIds: ["missing-field"]}}]})).toMatchObject({status: "rejected", code: "unknownField"});
    stopRepair(); expect(afterRepairNotify).not.toHaveBeenCalled(); expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document().pivotTables[pivotId]).toEqual(report);
    expect(retained().resultRevision).toBe(1); expect(total()).toEqual({kind: "number", value: 30});
    const recovered = await commit({kind: "pivot.refresh", pivotIds: [pivotId]});
    expect(retained()).toMatchObject({resultRevision: 2, sourceChanged: false}); expect(total()).toEqual({kind: "number", value: 30});
    const after = runtime.snapshot();
    expect((await runtime.restore(recovered.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(recovered.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {}); expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error("Expected reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(after.document()); expect(loaded.runtime.snapshot().pivotEditor(pivotId)).toEqual(after.pivotEditor(pivotId));}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
