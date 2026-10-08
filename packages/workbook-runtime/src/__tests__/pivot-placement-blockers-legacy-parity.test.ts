import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", region = "sales-source:field:1", sales = "sales-source:field:2";
it.each(["source", "cell", "merge", "table", "spill", "pivot", "outside"] as const)("reports the original %s placement blocker without consuming source/report identities", async kind => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10, formulaFunctionPacks: kind === "spill" ? FORMULA_FUNCTION_PACKS : []}, () => {});
  const commit = async (command: WorkbookCommand) => expect((await runtime.execute(command)).status).toBe("committed");
  const create = (row: number, col = 0): Extract<WorkbookCommand, {kind: "pivot.create"}> => ({kind: "pivot.create", name: "Sales Pivot", sheetId, anchor: {row, col},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]},
    definition: {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum"}]}});
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    if (kind === "cell") await commit({kind: "cells.write", sheetId, writes: [{row: 5, col: 0, input: "Blocked"}]});
    if (kind === "merge") await commit({kind: "cells.merge", sheetId, range: {start: {row: 5, col: 0}, end: {row: 5, col: 1}}, mode: "all", coveredContent: "reject"});
    if (kind === "table") await commit({kind: "table.create", sheetId, start: {row: 5, col: 0}, end: {row: 6, col: 1}, name: "Table1"});
    if (kind === "spill") {
      await commit({kind: "cells.write", sheetId, writes: [{row: 5, col: 0, input: "=SEQUENCE(2,2)"}]});
      expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})?.spill).toEqual({kind: "anchor", width: 2, height: 2});
    }
    if (kind === "pivot") await commit({...create(5), name: "First"});
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    const command = kind === "pivot" ? {...create(6), source: {kind: "existing" as const, sourceId: "pivot-source-1"}}
      : create(kind === "source" ? 0 : kind === "outside" ? 30 : 5, kind === "outside" ? 9 : 0);
    const outcome = await runtime.execute(command); stop();
    if (kind === "outside") expect(outcome).toMatchObject({status: "rejected", code: "destinationOutOfBounds"});
    else {
      const bottomRight = kind === "source" ? {row: 2, col: 1} : kind === "cell" ? {row: 5, col: 0}
        : kind === "merge" ? {row: 5, col: 1} : kind === "pivot" ? {row: 8, col: 1} : {row: 6, col: 1};
      expect(outcome).toMatchObject({status: "rejected", code: "pivotCollision", pivotTableId: kind === "pivot" ? "pivot-2" : "pivot-1",
        blocking: {kind, bounds: {topLeft: {row: kind === "source" ? 0 : 5, col: 0}, bottomRight}}});
      if (outcome.status !== "rejected") throw Error("Expected collision");
      if (kind === "pivot") expect(outcome.blocking?.id).toBe("pivot-1");
      if (kind === "source") expect(outcome.blocking?.id).toBe("pivot-source-1");
      if (kind === "table") expect(outcome.blocking?.id).toBe("table-1");
      expect(Object.isFrozen(outcome.blocking?.bounds)).toBe(true);
    }
    expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(before.document());
    expect(notify).not.toHaveBeenCalled();
    await commit(kind === "pivot" ? {...create(20), source: {kind: "existing", sourceId: "pivot-source-1"}} : create(20));
    expect(Object.keys(runtime.snapshot().document().pivotTables)).toEqual(kind === "pivot" ? ["pivot-1", "pivot-2"] : ["pivot-1"]);
    expect(Object.keys(runtime.snapshot().document().pivotSources)).toEqual(["pivot-source-1"]);
  } finally {runtime.dispose();}
});
