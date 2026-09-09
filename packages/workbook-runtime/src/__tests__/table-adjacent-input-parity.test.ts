import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1", tableId = "table-1";
it("preserves adjacent input and grouped paste growth through new columns manual overrides and an outside corner", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const edit = async (row: number, col: number, input: string) => expect((await runtime.execute({kind: "cells.edit", sheetId, row, col, input})).status).toBe("committed");
  const input = (row: number, col: number) => runtime.snapshot().cell(sheetId, {row, col})?.input;
  const footprint = (row: number, col: number) => expect(runtime.snapshot().tables[tableId].range).toEqual({start: {row: 0, col: 0}, end: {row, col}});
  try {
    const rows = [["Product", "Qty", "Price", "Amount"], ["Tea", "2", "5"], ["Coffee", "3", "7"]];
    expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: rows.flatMap((cells, row) => cells.map((input, col) => ({row, col, input})))})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "SalesData", start: {row: 0, col: 0}, end: {row: 2, col: 3}})).status).toBe("committed");
    await edit(1, 3, "=[@Qty]*[@Price]"); await edit(3, 1, "4");
    footprint(3, 3); expect(input(3, 3)).toBe("=[@Qty]*[@Price]");
    await edit(3, 2, "6");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 3})?.value).toEqual({kind: "number", value: 24});
    await edit(1, 4, "=[@Amount]*0.1");
    expect(runtime.snapshot().tables[tableId].columns.map(column => column.name)).toEqual(["Product", "Qty", "Price", "Amount", "Column5"]);
    expect(input(0, 4)).toBe("Column5");
    for (const row of [1, 2, 3]) expect(input(row, 4)).toBe("=[@Amount]*0.1");
    const tax = runtime.snapshot().cell(sheetId, {row: 3, col: 4})?.value;
    if (typeof tax !== "object" || tax === null || !("value" in tax)) throw Error("Expected numeric tax");
    expect(tax.value).toBeCloseTo(2.4);
    expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 4, col: 0, input: "Cake"}, {row: 4, col: 1, input: "5"}, {row: 4, col: 2, input: "8"},
      {row: 5, col: 0, input: "Pie"}, {row: 5, col: 1, input: "6"}, {row: 5, col: 2, input: "9"},
    ]})).status).toBe("committed");
    footprint(5, 4);
    for (const row of [4, 5]) {expect(input(row, 3)).toBe("=[@Qty]*[@Price]"); expect(input(row, 4)).toBe("=[@Amount]*0.1");}
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 3})?.value).toEqual({kind: "number", value: 40});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 3})?.value).toEqual({kind: "number", value: 54});
    await edit(6, 3, "manual");
    footprint(6, 4); expect(input(6, 3)).toBe("manual");
    expect(runtime.snapshot().tables[tableId].columns[3].calculatedFormulaOverrides).toEqual({6: true});
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 7, col: 0, input: "Jam"}, {row: 7, col: 1, input: "7"}, {row: 7, col: 5, input: "Outside"},
    ]});
    expect(result.status).toBe("committed"); footprint(7, 4); expect(input(7, 5)).toBe("Outside");
    if (result.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("keeps table totals and filtered rows aligned across body row insertion and deletion", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const totalsAt = (row: number, value: number) => {
    expect(runtime.snapshot().cell(sheetId, {row, col: 0})?.input).toBe("Total");
    expect(runtime.snapshot().cell(sheetId, {row, col: 1})?.input).toBe("=SUBTOTAL(109,SalesData[Amount])");
    expect(runtime.snapshot().cell(sheetId, {row, col: 1})?.value).toEqual({kind: "number", value});
  };
  try {
    const rows = [["Status", "Amount"], ["Open", "10"], ["Closed", "20"], ["Open", "30"]];
    expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: rows.flatMap((cells, row) => cells.map((input, col) => ({row, col, input})))})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, name: "SalesData", start: {row: 0, col: 0}, end: {row: 3, col: 1}})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.setTotalsVisible", tableId, visible: true})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.setColumnTotal", tableId, columnId: runtime.snapshot().tables[tableId].columns[1].id, total: {kind: "aggregate", function: "sum"}})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {0: {type: "equals", value: "Open"}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.spliceRows", tableId, operation: "insert", index: 1, count: 1})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 5, col: 1}}, showTotals: true});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})).toBeUndefined();
    totalsAt(5, 40);
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({2: true, 3: true});
    await runtime.execute({kind: "cells.edit", sheetId, row: 2, col: 0, input: "Open"});
    await runtime.execute({kind: "cells.edit", sheetId, row: 2, col: 1, input: "40"});
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({3: true});
    totalsAt(5, 80);
    expect((await runtime.execute({kind: "table.spliceRows", tableId, operation: "delete", index: 1, count: 1})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}, showTotals: true});
    totalsAt(4, 40);
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({2: true});
  } finally {runtime.dispose();}
});
