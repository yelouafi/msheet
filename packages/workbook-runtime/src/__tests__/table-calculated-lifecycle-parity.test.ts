import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1", tableId = "table-1";
it("fills calculated columns, extends followers, shifts a blank override and releases cleared definitions", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const edit = async (row: number, col: number, input: string) => expect((await runtime.execute({kind: "cells.edit", sheetId, row, col, input})).status).toBe("committed");
  const input = (row: number, col: number) => runtime.snapshot().cell(sheetId, {row, col})?.input;
  const number = (row: number, col: number) => {
    const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
    if (typeof value !== "object" || value === null || !("value" in value)) throw Error("Expected numeric cell");
    return value.value;
  };
  try {
    const rows = [["Product", "Qty", "Price", "Amount", "Tax"], ["Tea", "2", "5"], ["Coffee", "3", "7"]];
    await runtime.execute({kind: "cells.editMany", sheetId, writes: rows.flatMap((cells, row) => cells.map((input, col) => ({row, col, input})))});
    expect((await runtime.execute({kind: "table.create", sheetId, name: "SalesData", start: {row: 0, col: 0}, end: {row: 2, col: 4}})).status).toBe("committed");
    await edit(1, 3, "=[@Qty]*[@Price]");
    expect(runtime.snapshot().tables[tableId].columns[3].calculatedFormula).toBe("=[@Qty]*[@Price]");
    expect(input(1, 3)).toBe("=[@Qty]*[@Price]"); expect(input(2, 3)).toBe("=[@Qty]*[@Price]");
    expect(number(1, 3)).toBe(10); expect(number(2, 3)).toBe(21);
    await edit(1, 4, "=B2*0.1");
    expect(runtime.snapshot().tables[tableId].columns[4].calculatedFormula).toBe("=B2*0.1");
    expect(input(1, 4)).toBe("=B2*0.1"); expect(input(2, 4)).toBe("=B3*0.1");
    expect(number(1, 4)).toBeCloseTo(0.2); expect(number(2, 4)).toBeCloseTo(0.3);
    await edit(3, 0, "Cake"); await edit(3, 1, "4"); await edit(3, 2, "6");
    expect(runtime.snapshot().tables[tableId].range).toEqual({start: {row: 0, col: 0}, end: {row: 3, col: 4}});
    expect(input(3, 3)).toBe("=[@Qty]*[@Price]"); expect(input(3, 4)).toBe("=B4*0.1");
    expect(number(3, 3)).toBe(24); expect(number(3, 4)).toBeCloseTo(0.4);
    await edit(2, 4, "");
    expect(runtime.snapshot().tables[tableId].columns[4]).toMatchObject({calculatedFormula: "=B2*0.1", calculatedFormulaOverrides: {2: true}});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 4})).toBeUndefined();
    // Targeted body insertion shifts the whole worksheet and expands this table.
    expect((await runtime.execute({kind: "table.spliceRows", tableId, operation: "insert", index: 1, count: 1})).status).toBe("committed");
    await edit(2, 1, "5"); await edit(2, 2, "8");
    expect(input(2, 3)).toBe("=[@Qty]*[@Price]"); expect(input(2, 4)).toBe("=B3*0.1");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 4})).toBeUndefined();
    expect(input(4, 4)).toBe("=B5*0.1");
    expect(runtime.snapshot().tables[tableId].columns[4].calculatedFormulaOverrides).toEqual({3: true});
    expect(number(2, 3)).toBe(40); expect(number(2, 4)).toBeCloseTo(0.5);
    await edit(3, 4, "=B4*0.1");
    expect(runtime.snapshot().tables[tableId].columns[4].calculatedFormulaOverrides).toBeUndefined();
    expect(input(3, 4)).toBe("=B4*0.1");
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "cells.clearContent", sheetId, ranges: [{start: {row: 1, col: 4}, end: {row: 4, col: 4}}]});
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[4].calculatedFormula).toBeUndefined();
    expect(runtime.snapshot().tables[tableId].columns[4].calculatedFormulaOverrides).toBeUndefined();
    if (result.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
