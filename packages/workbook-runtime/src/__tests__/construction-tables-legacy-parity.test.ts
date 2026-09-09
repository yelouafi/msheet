import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime} from "../index";
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};

async function fixture() {
  const runtime = createWorkbookRuntime({rows: 60, cols: 16, ...options}, () => {});
  try {
    const values = [["Product", "Amount"], ["Tea", "10"], ["Coffee", "20"],
      ["Archived product", "Archived amount"], ["Mint", "30"], ["Lemon", "40"]];
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1",
      writes: values.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
    for (const [row, name] of [[0, "Orders"], [3, "Archive"]] as const)
      expect((await runtime.execute({kind: "table.create", sheetId: "sheet-1", name,
        start: {row, col: 0}, end: {row: row + 2, col: 1}})).status).toBe("committed");
    return JSON.parse(JSON.stringify(runtime.snapshot().document()));
  } finally {runtime.dispose();}
}
function imported(document: Awaited<ReturnType<typeof fixture>>) {
  const {results, ...authored} = document;
  return importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, options, () => {});
}

it("rejects all original malformed table identities and geometry through loading and import", async () => {
  for (const defect of ["width", "column identity", "index", "name", "overlap"]) {
    const document = await fixture(), table = document.tables["table-1"], other = document.tables["table-2"];
    if (defect === "width") table.columns.pop();
    if (defect === "column identity") table.columns[1].id = table.columns[0].id;
    if (defect === "index") table.columns[1].index = 0;
    if (defect === "name") other.name = "orders";
    if (defect === "overlap") other.range = {start: {row: 2, col: 1}, end: {row: 4, col: 2}};
    expect(loadWorkbookRuntime(document, options, () => {}), defect).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(imported(document), defect).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});

it("rejects malformed typed table flags styles and total functions before import normalization", async () => {
  for (const defect of ["header", "totals", "style", "style boolean", "total function"]) {
    const document = await fixture(), table = document.tables["table-1"];
    if (defect === "header") table.hasHeaders = "yes";
    if (defect === "totals") table.showTotals = "yes";
    if (defect === "style") table.style = false;
    if (defect === "style boolean") table.style.showHeaderRow = "yes";
    if (defect === "total function") table.columns[0].total = {function: "median"};
    expect(loadWorkbookRuntime(document, options, () => {}), defect).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(imported(document), defect).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});

it("imports all original legal totals and exact style options then reloads their materialized document", async () => {
  for (const totalFunction of ["none", "sum", "average", "count", "countNums", "min", "max", "stdDev", "var"]) {
    const document = await fixture(), table = document.tables["table-1"];
    table.showTotals = true;
    table.style = {showHeaderRow: true, showFilterButtons: false, bandedRows: false,
      bandedColumns: true, firstColumn: true, lastColumn: false};
    table.columns[0].total = {function: totalFunction,
      ...(totalFunction === "none" ? {customFormula: "=COUNTA(Orders[Product])"} : {})};
    // The replacement document records retained total-row content explicitly.
    // The old constructor fixture leaves Coffee/20 in the newly designated row.
    for (const column of table.columns)
      column.totalOverride = document.sheets["sheet-1"].cells.find((cell: {row: number; col: number}) => cell.row === 2 && cell.col === column.index).data.content;
    const loaded = imported(document);
    expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      const restored = loaded.runtime.snapshot().tables["table-1"];
      expect(restored).toMatchObject({showTotals: true, style: table.style});
      expect(restored.columns[0].total).toEqual(table.columns[0].total);
      const saved = JSON.parse(JSON.stringify(loaded.runtime.snapshot().document()));
      const reloaded = loadWorkbookRuntime(saved, options, () => {});
      expect(reloaded.status).toBe("loaded");
      if (reloaded.status === "loaded") {
        expect(reloaded.runtime.snapshot().document()).toEqual(saved);
        reloaded.runtime.dispose();
      }
    } finally {loaded.runtime.dispose();}
  }
});
