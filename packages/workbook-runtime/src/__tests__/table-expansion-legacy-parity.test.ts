import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1", tableId = "table-1";
async function fixture(rows: string[][]) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: rows.flatMap((cells, row) => cells.map((input, col) => ({row, col, input})))})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.create", sheetId, name: "SalesData", start: {row: 0, col: 0}, end: {row: rows.length - 1, col: rows[0].length - 1}})).status).toBe("committed");
  return runtime;
}
const basic = [["Product", "Qty"], ["Tea", "2"], ["Coffee", "3"]];
it("expands for adjacent whitespace text but not an empty input", async () => {
  const runtime = await fixture(basic.slice(0, 2));
  try {
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 2, col: 0, input: "   "})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})).toMatchObject({input: "   ", value: "   ", source: {kind: "text"}});
    expect(runtime.snapshot().tables[tableId].range).toEqual({start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 3, col: 0, input: ""})).status).toBe("unchanged");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})).toBeUndefined();
    expect(runtime.snapshot().tables[tableId].range.end).toEqual({row: 2, col: 1});
  } finally {runtime.dispose();}
});
it("grows both axes from one grouped paste and reapplies calculated followers and filters", async () => {
  const runtime = await fixture([["Product", "Qty", "Price", "Amount"], ["Tea", "2", "5", ""], ["Coffee", "3", "7", ""]]);
  try {
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 3, input: "=[@Qty]*[@Price]"})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {0: {type: "equals", value: "Tea"}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 0, col: 4, input: "Tax"}, {row: 1, col: 4, input: "=[@Amount]*0.1"},
      {row: 3, col: 0, input: "Tea"}, {row: 3, col: 1, input: "5"}, {row: 3, col: 2, input: "8"},
      {row: 4, col: 0, input: "Cake"}, {row: 4, col: 1, input: "6"}, {row: 4, col: 2, input: "9"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 4, col: 4}}, columns: [
      {name: "Product"}, {name: "Qty"}, {name: "Price"}, {name: "Amount", calculatedFormula: "=[@Qty]*[@Price]"}, {name: "Tax", calculatedFormula: "=[@Amount]*0.1"},
    ]});
    for (const row of [3, 4]) expect(runtime.snapshot().cell(sheetId, {row, col: 3})?.input).toBe("=[@Qty]*[@Price]");
    for (const row of [2, 3, 4]) expect(runtime.snapshot().cell(sheetId, {row, col: 4})?.input).toBe("=[@Amount]*0.1");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 3})?.value).toEqual({kind: "number", value: 40});
    const tax = runtime.snapshot().cell(sheetId, {row: 4, col: 4})?.value;
    expect(tax).toMatchObject({kind: "number"});
    if (typeof tax !== "object" || tax === null || !("value" in tax)) throw Error("Expected numeric tax");
    expect(tax.value).toBeCloseTo(5.4);
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({2: true, 4: true});
  } finally {runtime.dispose();}
});
it("stops growth at row and column gaps while retaining distant pasted inputs", async () => {
  const runtime = await fixture(basic);
  try {
    expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 3, col: 0, input: "Cake"}, {row: 5, col: 0, input: "Pie"}, {row: 0, col: 3, input: "SkippedColumn"},
    ]})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].range).toEqual({start: {row: 0, col: 0}, end: {row: 3, col: 1}});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})?.input).toBe("Pie");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.input).toBe("SkippedColumn");
  } finally {runtime.dispose();}
});
it("reapplies an existing filter to an automatically added table row", async () => {
  const runtime = await fixture([["Status", "Amount"], ["Open", "10"], ["Closed", "20"]]);
  try {
    expect((await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {0: {type: "equals", value: "Open"}}})).status).toBe("committed");
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({2: true});
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 3, col: 0, input: "Closed"})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].range).toEqual({start: {row: 0, col: 0}, end: {row: 3, col: 1}});
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({2: true, 3: true});
  } finally {runtime.dispose();}
});
async function totals() {
  const runtime = await fixture([["Product", "Amount"], ["Tea", "10"], ["Coffee", "20"]]);
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId, visible: true})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.setColumnTotal", tableId, columnId: runtime.snapshot().tables[tableId].columns[1].id, total: {kind: "aggregate", function: "sum"}})).status).toBe("committed");
  return runtime;
}
it("does not admit input below totals while admitting an adjacent header column", async () => {
  const runtime = await totals();
  try {
    expect((await runtime.execute({kind: "cells.editMany", sheetId, writes: [{row: 0, col: 2, input: "Tax"}, {row: 4, col: 0, input: "Outside"}]})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, showTotals: true});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.input).toBe("Total");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.input).toBe("=SUBTOTAL(109,SalesData[Amount])");
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})?.input).toBe("Outside");
  } finally {runtime.dispose();}
});
it("preserves total labels formulas values and the new blank total on column expansion", async () => {
  const runtime = await totals();
  try {
    expect((await runtime.execute({kind: "cells.edit", sheetId, row: 0, col: 2, input: "Tax"})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, showTotals: true});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.input).toBe("Tax");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.input).toBe("Total");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.input).toBe("=SUBTOTAL(109,SalesData[Amount])");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 2})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 30});
  } finally {runtime.dispose();}
});
