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

it("adds table total rows with SUBTOTAL formulas outside filters and sorts", async () => {
  const {runtime, commit} = fixture(), tableId = "table-1";
  const cell = (col: number) => runtime.snapshot().cell(sheetId, {row: 4, col});
  try {
    for (const [row, col, input] of [[0, 0, "Status"], [0, 1, "Amount"], [1, 0, "Open"], [1, 1, "10"],
      [2, 0, "Closed"], [2, 1, "20"], [3, 0, "Open"], [3, 1, "30"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 1}, name: "SalesData"});
    expect(runtime.snapshot().tables[tableId]).toBeDefined();
    await commit({kind: "table.setTotalsVisible", tableId, visible: true});
    expect(runtime.snapshot().tables[tableId]).toMatchObject({showTotals: true, range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}});
    expect(cell(0)?.input).toBe("Total");
    const columnId = runtime.snapshot().tables[tableId].columns[1].id;
    for (const [fn, code, value] of [["sum", 109, 60], ["var", 110, 100], ["sum", 109, 60]] as const) {
      await commit({kind: "table.setColumnTotal", tableId, columnId, total: {kind: "aggregate", function: fn}});
      expect(runtime.snapshot().tables[tableId].columns[1].total).toEqual({function: fn});
      // Generated totals explicitly qualify the table; the original used its implicit table context.
      expect(cell(1)?.input).toBe(`=SUBTOTAL(${code},SalesData[Amount])`);
      expect(cell(1)?.value).toEqual({kind: "number", value});
    }
    await commit({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {0: {type: "equals", value: "Open"}}});
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({2: true});
    expect(cell(1)?.value).toEqual({kind: "number", value: 40});
    await commit({kind: "table.sort", tableId, keys: [{kind: "value", col: 1, order: "desc"}]});
    expect(cell(0)?.input).toBe("Total");
    expect(cell(1)?.input).toBe("=SUBTOTAL(109,SalesData[Amount])");
    expect(cell(1)?.value).toEqual({kind: "number", value: 40});
    await commit({kind: "table.setTotalsVisible", tableId, visible: false});
    expect(runtime.snapshot().tables[tableId].range).toEqual({start: {row: 0, col: 0}, end: {row: 3, col: 1}});
    expect(cell(0)).toBeUndefined();
    expect(cell(1)).toBeUndefined();
  } finally {runtime.dispose();}
});
