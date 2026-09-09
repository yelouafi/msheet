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

it("creates Excel-style table metadata with generated names and columns", async () => {
  const {runtime, commit} = fixture();
  try {
    for (const [row, col, input] of [[0, 0, "Product"], [0, 1, "Amount"], [1, 0, "Tea"], [1, 1, "10"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 1}});
    const table = runtime.snapshot().tables["table-1"];
    expect(table).toMatchObject({id: "table-1", name: "Table1", sheetId,
      range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, hasHeaders: true,
      columns: [{id: "column_1", name: "Product", index: 0}, {id: "column_2", name: "Amount", index: 1}],
    });
    expect(Object.values(runtime.snapshot().tables).find(candidate => candidate.name === "Table1")).toEqual(table);
    expect(runtime.snapshot().tables[table.id]).toEqual(table);
  } finally {runtime.dispose();}
});

it("generates Excel-style table column names for missing and duplicate headers", async () => {
  const {runtime, commit} = fixture();
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Region"}]});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "Region"}]});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 2}, name: "SalesData", hasHeaders: true});
    expect(runtime.snapshot().tables["table-1"].columns.map(column => column.name)).toEqual(["Region", "Region2", "Column3"]);
    await commit({kind: "table.create", sheetId, start: {row: 4, col: 0}, end: {row: 5, col: 1}, hasHeaders: false});
    const withoutHeaders = runtime.snapshot().tables["table-2"];
    expect(withoutHeaders.name).toBe("Table1");
    expect(withoutHeaders.hasHeaders).toBe(false);
    expect(withoutHeaders.columns.map(column => column.name)).toEqual(["Column1", "Column2"]);
  } finally {runtime.dispose();}
});

it("validates table names and rejects overlapping table ranges", async () => {
  const {runtime, commit, reject} = fixture();
  try {
    for (const name of ["Sales Table", "A1", "R1C1", "C"])
      await reject({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 1}, name});
    await commit({kind: "name.setRange", name: "Sales", sheetId, start: {row: 9, col: 0}});
    await reject({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 1}, name: "Sales"});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 1}, name: "Orders"});
    expect(runtime.snapshot().tables["table-1"].name).toBe("Orders");
    await reject({kind: "table.create", sheetId, start: {row: 1, col: 1}, end: {row: 3, col: 2}, name: "Orders2"});
    await reject({kind: "table.create", sheetId, start: {row: -1, col: 0}, end: {row: 1, col: 1}, name: "OutOfGrid"});
  } finally {runtime.dispose();}
});

it("renames and removes table metadata through workbook methods", async () => {
  const {runtime, commit, reject} = fixture();
  try {
    for (const [row, col, input] of [[0, 0, "Status"], [0, 1, "Amount"], [1, 0, "Open"], [1, 1, "10"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 1}, name: "Orders"});
    await commit({kind: "table.create", sheetId, start: {row: 3, col: 0}, end: {row: 4, col: 1}, name: "Archive"});
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "=SUM(Orders[Amount])"}]});
    expect(runtime.snapshot().tables["table-1"]).toBeDefined();
    expect(runtime.snapshot().tables["table-2"]).toBeDefined();
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 10});
    await reject({kind: "table.rename", tableId: "table-1", name: "Archive"});
    await commit({kind: "table.rename", tableId: "table-1", name: "Q1_Orders"});
    const renamed = Object.values(runtime.snapshot().tables).find(table => table.name === "Q1_Orders");
    expect(renamed?.id).toBe("table-1");
    expect(Object.values(runtime.snapshot().tables).find(table => table.name === "Orders")).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.input).toBe("=SUM(Q1_Orders[Amount])");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 10});
    await commit({kind: "filter.set", target: {kind: "table", sheetId, tableId: "table-1"}, criteria: {0: {type: "equals", value: "Closed"}}});
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({1: true});
    await commit({kind: "table.delete", tableIds: [renamed!.id]});
    expect(runtime.snapshot().tables["table-1"]).toBeUndefined();
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({});
    await reject({kind: "table.delete", tableIds: ["table-1"]});
    expect(runtime.snapshot().tables["table-2"].name).toBe("Archive");
  } finally {runtime.dispose();}
});
