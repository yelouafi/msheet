import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1", tableId = "table-1";
const create = () => createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
it("sorts table rows by multiple keys with stable ties filtered totals and outside cells", async () => {
  const runtime = create();
  try {
    const rows = [["Region", "Product", "Qty", "Price"], ["West", "Tea", "1", "5"], ["East", "Pear", "2", "7"],
      ["East", "Banana", "5", "9"], ["West", "Coffee", "3", "11"], ["East", "Apricot", "5", "13"]];
    expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: rows.flatMap((cells, row) => cells.map((input, col) => ({row, col, input})))})).status).toBe("committed");
    await runtime.execute({kind: "cells.edit", sheetId, row: 2, col: 5, input: "outside"});
    await runtime.execute({kind: "table.create", sheetId, name: "SalesData", start: {row: 0, col: 0}, end: {row: 5, col: 3}});
    await runtime.execute({kind: "table.setTotalsVisible", tableId, visible: true});
    await runtime.execute({kind: "table.setColumnTotal", tableId, columnId: runtime.snapshot().tables[tableId].columns[3].id, total: {kind: "aggregate", function: "sum"}});
    await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {2: {type: "greaterThanOrEqual", value: 2}}});
    const before = runtime.snapshot();
    const command: SingleWorkbookCommand = {kind: "table.sort", tableId, keys: [{kind: "value", col: 0, order: "asc"}, {kind: "value", col: 2, order: "desc"}]};
    const result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    expect([1, 2, 3, 4, 5].map(row => [0, 1, 2, 3].map(col => runtime.snapshot().cell(sheetId, {row, col})?.input))).toEqual([
      ["East", "Banana", "5", "9"], ["East", "Apricot", "5", "13"], ["East", "Pear", "2", "7"], ["West", "Coffee", "3", "11"], ["West", "Tea", "1", "5"],
    ]);
    expect(runtime.snapshot().tables[tableId].filter?.sort).toEqual({kind: "value", col: 0, order: "asc"});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 5})?.input).toBe("outside");
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 0})?.input).toBe("Total");
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 3})).toMatchObject({input: "=SUBTOTAL(109,SalesData[Price])", value: {kind: "number", value: 40}});
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({5: true});
    expect((await runtime.execute(command)).status).toBe("unchanged");
    if (result.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("inserts and removes an interior worksheet column while retaining table column identities calculated cells and totals", async () => {
  const runtime = create();
  try {
    const rows = [["Product", "Qty", "Price", "Amount"], ["Tea", "2", "5"], ["Coffee", "3", "7"]];
    await runtime.execute({kind: "cells.editMany", sheetId, writes: rows.flatMap((cells, row) => cells.map((input, col) => ({row, col: col + 1, input})))});
    await runtime.execute({kind: "table.create", sheetId, name: "SalesData", start: {row: 0, col: 1}, end: {row: 2, col: 4}});
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 4, input: "=[@Qty]*[@Price]"});
    await runtime.execute({kind: "table.setTotalsVisible", tableId, visible: true});
    await runtime.execute({kind: "table.setColumnTotal", tableId, columnId: runtime.snapshot().tables[tableId].columns[3].id, total: {kind: "aggregate", function: "sum"}});
    const before = runtime.snapshot(), ids = before.tables[tableId].columns.map(column => column.id);
    expect(before.cell(sheetId, {row: 1, col: 4})?.value).toEqual({kind: "number", value: 10});
    expect(before.cell(sheetId, {row: 3, col: 4})?.value).toEqual({kind: "number", value: 31});
    const result = await runtime.execute({kind: "table.spliceColumns", tableId, operation: "insert", index: 1, count: 1});
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().tables[tableId]).toMatchObject({range: {start: {row: 0, col: 1}, end: {row: 3, col: 5}}, showTotals: true});
    expect(runtime.snapshot().tables[tableId].columns.map(column => column.name)).toEqual(["Product", "Column2", "Qty", "Price", "Amount"]);
    expect(runtime.snapshot().tables[tableId].columns.filter(column => column.name !== "Column2").map(column => column.id)).toEqual(ids);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.input).toBe("Column2");
    for (const row of [1, 2]) expect(runtime.snapshot().cell(sheetId, {row, col: 5})?.input).toBe("=[@Qty]*[@Price]");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 5})?.value).toEqual({kind: "number", value: 10});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 5})).toMatchObject({input: "=SUBTOTAL(109,SalesData[Amount])", value: {kind: "number", value: 31}});
    const inserted = runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(inserted)), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(inserted); loaded.runtime.dispose();}
    expect((await runtime.execute({kind: "table.spliceColumns", tableId, operation: "delete", index: 1, count: 1})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].range).toEqual({start: {row: 0, col: 1}, end: {row: 3, col: 4}});
    expect(runtime.snapshot().tables[tableId].columns.map(column => column.name)).toEqual(["Product", "Qty", "Price", "Amount"]);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 4})?.input).toBe("=[@Qty]*[@Price]");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 4})).toMatchObject({input: "=SUBTOTAL(109,SalesData[Amount])", value: {kind: "number", value: 31}});
  } finally {runtime.dispose();}
});
it("deletes the first table column while shifting filter criteria and totals and retaining one column", async () => {
  const runtime = create();
  try {
    const rows = [["Product", "Qty", "Price"], ["Tea", "2", "5"], ["Coffee", "3", "7"]];
    await runtime.execute({kind: "cells.editMany", sheetId, writes: rows.flatMap((cells, row) => cells.map((input, col) => ({row, col: col + 1, input})))});
    await runtime.execute({kind: "table.create", sheetId, name: "SalesData", start: {row: 0, col: 1}, end: {row: 2, col: 3}});
    await runtime.execute({kind: "table.setTotalsVisible", tableId, visible: true});
    await runtime.execute({kind: "table.setColumnTotal", tableId, columnId: runtime.snapshot().tables[tableId].columns[2].id, total: {kind: "aggregate", function: "sum"}});
    await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {2: {type: "equals", value: 2}}});
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({2: true});
    expect((await runtime.execute({kind: "table.spliceColumns", tableId, operation: "delete", index: 0, count: 1})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId]).toMatchObject({range: {start: {row: 0, col: 1}, end: {row: 3, col: 2}}, showTotals: true,
      filter: {criteria: {1: {type: "equals", value: 2}}}});
    expect(runtime.snapshot().tables[tableId].columns.map(column => column.name)).toEqual(["Qty", "Price"]);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.input).toBe("Total");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 2})?.input).toBe("=SUBTOTAL(109,SalesData[Price])");
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({2: true});
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "table.spliceColumns", tableId, operation: "delete", index: 0, count: 2})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("permanently invalidates references to a deleted table column while preserving surviving structured references", async () => {
  const runtime = create();
  try {
    const rows = [["Product", "Qty", "Price", "Amount"], ["Tea", "2", "5"], ["Coffee", "3", "7"]];
    await runtime.execute({kind: "cells.editMany", sheetId, writes: rows.flatMap((cells, row) => cells.map((input, col) => ({row, col, input})))});
    await runtime.execute({kind: "table.create", sheetId, name: "SalesData", start: {row: 0, col: 0}, end: {row: 2, col: 3}});
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 3, input: "=[@Qty]*[@Price]"});
    await runtime.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 0, col: 7, input: "=SUM(SalesData[Qty])"}, {row: 1, col: 7, input: "=SalesData[[#Headers],[Qty]]"}, {row: 2, col: 7, input: "=SUM(SalesData[Price])"},
    ]});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 7})?.value).toEqual({kind: "number", value: 5});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 7})?.value).toEqual({kind: "number", value: 12});
    expect((await runtime.execute({kind: "table.spliceColumns", tableId, operation: "delete", index: 1, count: 1})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns.map(column => column.name)).toEqual(["Product", "Price", "Amount"]);
    expect(runtime.snapshot().tables[tableId].columns[2].calculatedFormula).toBe("=#REF!*[@Price]");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 2})).toMatchObject({input: "=#REF!*[@Price]", value: {kind: "error", type: "#REF!"}});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 6})).toMatchObject({input: "=SUM(#REF!)", value: {kind: "error", type: "#REF!"}});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 6})).toMatchObject({input: "=#REF!", value: {kind: "error", type: "#REF!"}});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 6})).toMatchObject({input: "=SUM(SalesData[Price])", value: {kind: "number", value: 12}});
    await runtime.execute({kind: "cells.edit", sheetId, row: 0, col: 1, input: "Qty"});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 6})).toMatchObject({input: "=SUM(#REF!)", value: {kind: "error", type: "#REF!"}});
  } finally {runtime.dispose();}
});
