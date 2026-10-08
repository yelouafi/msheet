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

it("resolves Excel-style structured references against workbook tables", async () => {
  const {runtime, commit} = fixture(), tableId = "table-1";
  const edit = (row: number, col: number, input: string) => commit({kind: "cells.edit", sheetId, row, col, input});
  const cell = (row: number, col: number) => runtime.snapshot().cell(sheetId, {row, col});
  const number = (row: number, col: number, value: number) => expect(cell(row, col)?.value).toEqual({kind: "number", value});
  try {
    for (const [row, col, input] of [[0, 0, "Product"], [0, 1, "Amount"], [0, 2, "Double"], [1, 0, "Tea"],
      [1, 1, "10"], [2, 0, "Coffee"], [2, 1, "20"]] as const) await edit(row, col, input);
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 2}, name: "SalesData"});
    expect(runtime.snapshot().tables[tableId]).toBeDefined();
    await edit(0, 4, "=SUM(SalesData[Amount])");
    await edit(1, 2, "=[@Amount]*2");
    await edit(2, 2, "=[@[Amount]]*2");
    await edit(1, 4, "=SalesData[[#Headers],[Amount]]");
    number(0, 4, 30); number(1, 2, 20); number(2, 2, 40);
    expect(cell(1, 4)?.value).toBe("Amount");
    await edit(2, 1, "25"); number(0, 4, 35); number(2, 2, 50);
    await edit(3, 0, "Cake"); await edit(3, 1, "5");
    expect(runtime.snapshot().tables[tableId].range).toEqual({start: {row: 0, col: 0}, end: {row: 3, col: 2}});
    number(0, 4, 40);
    await edit(3, 1, "7"); number(0, 4, 42);
    await commit({kind: "table.setTotalsVisible", tableId, visible: true});
    await commit({kind: "table.setColumnTotal", tableId, columnId: runtime.snapshot().tables[tableId].columns[1].id, total: {kind: "aggregate", function: "sum"}});
    await edit(2, 4, "=SalesData[[#Totals],[Amount]]"); number(2, 4, 42);
    for (const [header, expected] of [["Revenue", "Revenue"], ["Product", "Product2"]] as const) {
      await edit(0, 1, header);
      expect(runtime.snapshot().tables[tableId].columns.map(column => column.name)).toEqual(["Product", expected, "Double"]);
      expect(cell(0, 4)?.input).toBe(`=SUM(SalesData[${expected}])`);
      expect(cell(1, 2)?.input).toBe(`=[@[${expected}]]*2`);
      expect(cell(2, 2)?.input).toBe(`=[@[${expected}]]*2`);
      expect(cell(1, 4)?.input).toBe(`=SalesData[[#Headers],[${expected}]]`);
      expect(cell(2, 4)?.input).toBe(`=SalesData[[#Totals],[${expected}]]`);
      // Generated total formulas use explicit table qualification.
      expect(cell(4, 1)?.input).toBe(`=SUBTOTAL(109,SalesData[${expected}])`);
      number(0, 4, 42); number(2, 2, 50); number(2, 4, 42);
    }
  } finally {runtime.dispose();}
});
