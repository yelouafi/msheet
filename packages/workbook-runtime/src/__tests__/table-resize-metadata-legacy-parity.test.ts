import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1";
function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(after.document()); expect(loaded.runtime.snapshot().tables).toEqual(after.tables);}
    finally {loaded.runtime.dispose();}
  }
  return {runtime, commit};
}

it("resizes table metadata and preserves valid filter state", async () => {
  const {runtime, commit} = fixture(), tableId = "table-1";
  try {
    for (const [row, col, input] of [[0, 0, "Product"], [0, 1, "Amount"], [0, 2, "Region"], [0, 3, "Channel"],
      [1, 0, "Tea"], [1, 1, "10"], [1, 2, "West"], [2, 0, "Coffee"], [2, 1, "20"], [2, 2, "East"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 2}, name: "SalesData"});
    expect(runtime.snapshot().tables[tableId]).toBeDefined();
    const target = {kind: "table" as const, sheetId, tableId};
    await commit({kind: "filter.set", target, criteria: {0: {type: "equals", value: "Tea"}}});
    await commit({kind: "filter.set", target, criteria: {0: {type: "equals", value: "Tea"}, 2: {type: "equals", value: "West"}}});
    await commit({kind: "table.sort", tableId, keys: [{kind: "value", col: 1, order: "asc"}]});
    await commit({kind: "table.resizeColumns", tableId, columns: 2, totalsContentPolicy: "reject"});
    expect(runtime.snapshot().tables[tableId]).toMatchObject({
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
      columns: [{name: "Product", index: 0}, {name: "Amount", index: 1}],
      filter: {criteria: {0: {type: "equals", value: "Tea"}}, sort: {kind: "value", col: 1, order: "asc"}},
    });
    expect(runtime.snapshot().tables[tableId].filter?.criteria[2]).toBeUndefined();
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({2: true});
    await commit({kind: "table.resizeColumns", tableId, columns: 4, totalsContentPolicy: "reject"});
    expect(runtime.snapshot().tables[tableId].columns.map(column => column.name)).toEqual(["Product", "Amount", "Region", "Channel"]);
    expect(runtime.snapshot().tables[tableId].filter?.criteria).toEqual({0: {type: "equals", value: "Tea"}});
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({2: true});
  } finally {runtime.dispose();}
});
