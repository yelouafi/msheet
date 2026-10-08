import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
async function fixture(formula: string) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Total"}, {row: 1, col: 0, input: "A"}, {row: 4, col: 4, input: "7"},
  ]});
  expect((await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}})).status).toBe("committed");
  const columnId = runtime.snapshot().tables["table-1"].columns[1].id;
  expect((await runtime.execute({kind: "table.setColumnTotal", tableId: "table-1", columnId, total: {kind: "formula", formula}})).status).toBe("committed");
  expect(runtime.snapshot().tables["table-1"].showTotals ?? false).toBe(false);
  return runtime;
}
it.each([
  {operation: "insert" as const, count: 2, formula: "=SUM(E19:E20)"},
  {operation: "delete" as const, count: 1, formula: "=SUM(D5:F7)"},
])("rejects $operation that would corrupt a hidden table total", async ({operation, count, formula}) => {
  const runtime = await fixture(formula);
  try {
    const before = runtime.snapshot();
    let publications = 0; runtime.subscribe(() => publications++);
    expect(await runtime.execute({kind: "range.shiftCells", sheetId, axis: "row", operation,
      range: {start: {row: 4, col: 4}, end: {row: 4 + count - 1, col: 4}}})).toMatchObject({status: "rejected", code: "invalidCellShift"});
    expect(runtime.snapshot()).toBe(before);
    expect(publications).toBe(0);
  } finally {runtime.dispose();}
});
it("rewrites an exact hidden total reference and evaluates it when totals become visible after reload", async () => {
  const runtime = await fixture("=E5");
  try {
    const before = runtime.snapshot();
    const result = await runtime.execute({kind: "range.shiftCells", sheetId, axis: "row", operation: "insert",
      range: {start: {row: 4, col: 4}, end: {row: 4, col: 4}}});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected safe shift");
    expect(runtime.snapshot().tables["table-1"].columns[1].total?.customFormula).toBe("=E6");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      expect((await loaded.runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 7});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("allows removal of the column that owns an unsafe dormant formula", async () => {
  const runtime = await fixture("=SUM(A1:B5)");
  try {
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "range.shiftCells", sheetId, axis: "column", operation: "delete",
      range: {start: {row: 0, col: 1}, end: {row: 2, col: 1}}});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected column owner removal");
    expect(runtime.snapshot().tables["table-1"].columns).toHaveLength(1);
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before);
  } finally {runtime.dispose();}
});
