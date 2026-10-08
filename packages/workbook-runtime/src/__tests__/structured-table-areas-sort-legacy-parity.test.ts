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

it("resolves structured reference spans, areas, and special column names", async () => {
  const {runtime, commit} = fixture(), tableId = "table-1";
  const edit = (row: number, col: number, input: string) => commit({kind: "cells.edit", sheetId, row, col, input});
  const cell = (row: number, col: number) => runtime.snapshot().cell(sheetId, {row, col});
  const number = (row: number, col: number, value: number) => expect(cell(row, col)?.value).toEqual({kind: "number", value});
  try {
    for (const [row, col, input] of [[0, 0, "Product"], [0, 1, "Sales Amount"], [0, 2, "Tax %"], [0, 3, "Net Total"],
      [1, 0, "Tea"], [1, 1, "10"], [1, 2, "1"], [2, 0, "Coffee"], [2, 1, "20"], [2, 2, "2"]] as const) await edit(row, col, input);
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 3}, name: "SalesData"});
    expect(runtime.snapshot().tables[tableId]).toBeDefined();
    await edit(1, 3, "=[@[Sales Amount]]-[@[Tax %]]");
    for (const [row, input] of ["=SUM(SalesData[[Sales Amount]:[Tax %]])", "=SUM(SalesData[[#Data],[Sales Amount]:[Tax %]])",
      "=SUM(SalesData[#Data])", "=SalesData[[#Headers],[Tax %]]", "=SalesData[@[Sales Amount]]", "=SalesData[[#This Row],[Sales Amount]]"].entries()) await edit(row, 5, input);
    number(1, 3, 9); number(2, 3, 18); number(0, 5, 33); number(1, 5, 33); number(2, 5, 60);
    expect(cell(3, 5)?.value).toBe("Tax %");
    expect(cell(4, 5)?.value).toMatchObject({kind: "error"});
    expect(cell(5, 5)?.value).toMatchObject({kind: "error"});
    await commit({kind: "table.setTotalsVisible", tableId, visible: true});
    await commit({kind: "table.setColumnTotal", tableId, columnId: runtime.snapshot().tables[tableId].columns[1].id, total: {kind: "aggregate", function: "sum"}});
    await edit(6, 5, "=SalesData[[#Totals],[Sales Amount]]"); number(6, 5, 30);
    await edit(0, 2, "Tax Total %");
    expect(runtime.snapshot().tables[tableId].columns.map(column => column.name)).toEqual(["Product", "Sales Amount", "Tax Total %", "Net Total"]);
    expect(cell(1, 3)?.input).toBe("=[@[Sales Amount]]-[@[Tax Total %]]");
    expect(cell(0, 5)?.input).toBe("=SUM(SalesData[[Sales Amount]:[Tax Total %]])");
    expect(cell(1, 5)?.input).toBe("=SUM(SalesData[[#Data],[Sales Amount]:[Tax Total %]])");
    expect(cell(3, 5)?.input).toBe("=SalesData[[#Headers],[Tax Total %]]");
    expect(cell(6, 5)?.input).toBe("=SalesData[[#Totals],[Sales Amount]]");
    number(1, 3, 9); number(0, 5, 33); expect(cell(3, 5)?.value).toBe("Tax Total %");
  } finally {runtime.dispose();}
});

it("keeps current-row structured references aligned after table sorting", async () => {
  const {runtime, commit} = fixture(), tableId = "table-1";
  try {
    for (const [row, col, input] of [[0, 0, "Product"], [0, 1, "Qty"], [0, 2, "Price"], [0, 3, "Amount"],
      [1, 0, "Tea"], [1, 1, "2"], [1, 2, "5"], [2, 0, "Banana"], [2, 1, "4"], [2, 2, "6"],
      [3, 0, "Coffee"], [3, 1, "3"], [3, 2, "7"]] as const) await commit({kind: "cells.edit", sheetId, row, col, input});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 3}, name: "SalesData"});
    expect(runtime.snapshot().tables[tableId]).toBeDefined();
    await commit({kind: "cells.edit", sheetId, row: 1, col: 3, input: "=[@Qty]*[@Price]"});
    await commit({kind: "table.sort", tableId, keys: [{kind: "value", col: 0, order: "asc"}]});
    expect([1, 2, 3].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual(["Banana", "Coffee", "Tea"]);
    for (const [index, value] of [24, 21, 10].entries()) {
      const cell = runtime.snapshot().cell(sheetId, {row: index + 1, col: 3});
      expect(cell?.input).toBe("=[@Qty]*[@Price]");
      expect(cell?.value).toEqual({kind: "number", value});
    }
  } finally {runtime.dispose();}
});
