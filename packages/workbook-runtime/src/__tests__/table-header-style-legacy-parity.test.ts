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
  async function reject(command: WorkbookCommand) {
    const before = runtime.snapshot();
    expect((await runtime.execute(command)).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
  }
  return {runtime, commit, reject};
}

it("updates table style options without changing table structure", async () => {
  const {runtime, commit} = fixture(), tableId = "table-1";
  try {
    for (const [row, col, input] of [[0, 0, "Product"], [0, 1, "Amount"], [1, 0, "Tea"], [1, 1, "10"], [2, 0, "Coffee"], [2, 1, "20"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}, name: "SalesData"});
    expect(runtime.snapshot().tables[tableId]).toBeDefined();
    expect(runtime.snapshot().tables[tableId].style).toEqual({
      showHeaderRow: true, showFilterButtons: true, bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false,
    });
    await commit({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {0: {type: "equals", value: "Tea"}}});
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({2: true});
    await commit({kind: "table.setStyle", tableId, options: {
      showHeaderRow: false, showFilterButtons: true, bandedRows: false, bandedColumns: true, firstColumn: true, lastColumn: true,
    }});
    expect(runtime.snapshot().tables[tableId]).toMatchObject({id: tableId,
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
      style: {showHeaderRow: false, showFilterButtons: false, bandedRows: false, bandedColumns: true, firstColumn: true, lastColumn: true},
    });
    expect(runtime.snapshot().tables[tableId].hasHeaders).toBe(true);
    expect(runtime.snapshot().tables[tableId].filter).toBeUndefined();
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.input).toBe("Product");
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "table.setStyle", tableId, options: {showHeaderRow: false}})).status).toBe("unchanged");
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});

it("does not apply table filters or sorts while the header row is hidden", async () => {
  const {runtime, commit, reject} = fixture(), tableId = "table-1";
  try {
    for (const [row, col, input] of [[0, 0, "Status"], [0, 1, "Amount"], [1, 0, "Pending"], [1, 1, "30"],
      [2, 0, "Open"], [2, 1, "10"], [3, 0, "Closed"], [3, 1, "20"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 1}, name: "SalesData"});
    expect(runtime.snapshot().tables[tableId]).toBeDefined();
    await commit({kind: "table.setStyle", tableId, options: {showHeaderRow: false}});
    expect(runtime.snapshot().tables[tableId]).toMatchObject({style: {showHeaderRow: false, showFilterButtons: false}});
    const target = {kind: "table" as const, sheetId, tableId};
    await reject({kind: "filter.set", target, criteria: {0: {type: "equals", value: "Open"}}});
    await reject({kind: "filter.set", target, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, criteria: {0: {type: "equals", value: "Open"}}});
    await reject({kind: "table.sort", tableId, keys: [{kind: "value", col: 0, order: "asc"}]});
    await reject({kind: "table.sort", tableId, keys: [{kind: "color", col: 0, target: "bgColor"}]});
    expect(runtime.snapshot().tables[tableId].filter).toBeUndefined();
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.input).toBe("Pending");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.input).toBe("Open");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.input).toBe("Closed");
  } finally {runtime.dispose();}
});
