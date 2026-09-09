import {expect, it, vi} from "vitest";
import * as sourcePreparation from "../features/pivot-source";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", sourceId = "pivot-source-1", region = "sales-source:field:1", sales = "sales-source:field:2";
const definition = (summarizeBy: "sum" | "count" = "sum") => ({rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: `sales-${summarizeBy}`, sourceFieldId: sales, caption: summarizeBy === "sum" ? "Sum of Sales" : "Count of Sales", summarizeBy}]});
it("creates the original second manual report from the shared capture until explicit refresh", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  const commit = async (command: WorkbookCommand) => {
    const result = await runtime.execute(command); expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error("Expected commit"); return result;
  };
  const total = (id: string) => runtime.snapshot().cell(sheetId, runtime.snapshot().pivotEditor(id)!.retained!.range!.end)?.value;
  const capture = vi.spyOn(sourcePreparation, "preparePivotSource");
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit({kind: "pivot.create", name: "Cached Sum", sheetId, anchor: {row: 5, col: 0}, definition: definition(),
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]}});
    // The compound creation above captures the source that the old standalone
    // addPivotSource API captured before the original resolver counts began.
    capture.mockClear();
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "15"}]});
    const before = runtime.snapshot();
    const created = await commit({kind: "pivot.create", name: "Cached Count", sheetId, anchor: {row: 10, col: 0}, definition: definition(), source: {kind: "existing", sourceId}});
    expect(total("pivot-2")).toEqual({kind: "number", value: 30});
    expect(runtime.snapshot().pivotEditor("pivot-2")?.retained).toMatchObject({sourceRevision: 1, resultRevision: 1, sourceChanged: true});
    expect(capture).not.toHaveBeenCalled();
    await commit({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-2", definition: definition("count")}]});
    expect(total("pivot-2")).toEqual({kind: "number", value: 2}); expect(capture).not.toHaveBeenCalled();
    const stale = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
    expect(stale.status).toBe("loaded");
    if (stale.status === "loaded") {
      expect(stale.runtime.snapshot().document()).toEqual(runtime.snapshot().document());
      expect(stale.runtime.snapshot().cell(sheetId, {row: 8, col: 1})?.value).toEqual({kind: "number", value: 30});
      stale.runtime.dispose();
    }
    expect(capture).not.toHaveBeenCalled();
    await commit({kind: "pivot.refresh", pivotIds: ["pivot-1", "pivot-2"]});
    expect(total("pivot-1")).toEqual({kind: "number", value: 35}); expect(total("pivot-2")).toEqual({kind: "number", value: 2});
    expect(runtime.snapshot().pivotEditor("pivot-1")?.retained?.resultRevision).toBe(2);
    expect(runtime.snapshot().pivotEditor("pivot-2")?.retained?.resultRevision).toBe(3);
    // One shared capture per preparation, settlement and final-candidate check.
    expect(capture).toHaveBeenCalledTimes(3);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {}); expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(runtime.snapshot().document()); loaded.runtime.dispose();}
    // Creation history belongs to its original version, independent of later work.
    expect(created.commit.before.document()).toEqual(before.document());
  } finally {capture.mockRestore(); runtime.dispose();}
});
