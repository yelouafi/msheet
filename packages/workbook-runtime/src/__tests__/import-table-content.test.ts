import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime} from "../index";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, sheetId = "sheet-1";
async function fixture() {
  const runtime = createWorkbookRuntime({...options, rows: 20_000, cols: 5}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Qty"}, {row: 0, col: 1, input: "Amount"},
      {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"}]});
    await runtime.execute({kind: "table.create", name: "Sales", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    const columnId = runtime.snapshot().document().tables["table-1"].columns[1].id;
    await runtime.execute({kind: "table.setColumnFormula", tableId: "table-1", columnId, formula: "=A2*2", overridePolicy: "replace"});
    await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
    await runtime.execute({kind: "table.setColumnTotal", tableId: "table-1", columnId, total: {kind: "aggregate", function: "sum"}});
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const {results, ...authored} = document;
    const cells = authored.sheets[sheetId].cells as Array<{row: number; col: number; data: Record<string, unknown>}>;
    cells.find(cell => cell.row === 1 && cell.col === 1)!.data = {content: {kind: "literal", input: "99", value: {kind: "number", value: 99}, source: {kind: "number", fractionDigits: 0, isPercent: false}}, note: {text: "Keep", author: "Ada"}};
    authored.sheets[sheetId].cells = cells.filter(cell => !(cell.row === 2 && cell.col === 1));
    cells.find(cell => cell.row === 3 && cell.col === 1)!.data.content = {kind: "formula", formula: "=SUBTOTAL(109,[Amount])"};
    return {authored, retainedPivots: {}, evaluation: results.evaluation};
  } finally {runtime.dispose();}
}

it("explicitly reconciles table-owned formulas as overrides without changing worksheet content", async () => {
  const input = await fixture(), before = JSON.stringify(input);
  expect(importWorkbookRuntime(input, options, () => {}).status).toBe("rejected");
  expect(importWorkbookRuntime({...input, reconcileTables: []}, options, () => {}).status).toBe("rejected");
  const imported = importWorkbookRuntime({...input, reconcileTables: ["table-1"]}, options, () => {});
  expect(imported.status, JSON.stringify(imported)).toBe("loaded"); if (imported.status !== "loaded") throw Error(imported.message);
  try {
    const snapshot = imported.runtime.snapshot(), document = snapshot.document();
    expect(snapshot.cell(sheetId, {row: 1, col: 1})).toMatchObject({input: "99", note: {text: "Keep", author: "Ada"}});
    expect(snapshot.cell(sheetId, {row: 2, col: 1})).toBeUndefined();
    expect(snapshot.cell(sheetId, {row: 3, col: 1})).toMatchObject({input: "=SUBTOTAL(109,[Amount])", value: {kind: "number", value: 99}});
    expect(document.tables["table-1"].columns[1]).toMatchObject({calculatedFormula: "=A2*2", calculatedFormulaOverrides: {1: true, 2: true},
      total: {function: "sum"}, totalOverride: {kind: "formula", formula: "=SUBTOTAL(109,[Amount])"}});
    const reloaded = loadWorkbookRuntime(document, options, () => {});
    expect(reloaded.status).toBe("loaded");
    if (reloaded.status === "loaded") {expect(reloaded.runtime.snapshot().document()).toEqual(document); reloaded.runtime.dispose();}
    const forged = JSON.parse(JSON.stringify(document));
    delete forged.tables["table-1"].columns[1].totalOverride;
    expect(loadWorkbookRuntime(forged, options, () => {}).status).toBe("rejected");
  } finally {imported.runtime.dispose();}
  expect(JSON.stringify(input)).toBe(before);
});

it("rejects malformed or duplicate reconciliation identities without invoking list getters", async () => {
  const input = await fixture(), getter = vi.fn(() => "table-1");
  const accessor = Object.defineProperty([], "0", {get: getter});
  for (const reconcileTables of [null, "table-1", ["missing"], ["table-1", "table-1"], accessor, new Array(1)])
    expect(importWorkbookRuntime({...input, reconcileTables}, options, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  expect(getter).not.toHaveBeenCalled();
});

it("reconciles a 10,000-row sparse calculated column; the total that reads more than the limit is #CALC! and the export reloads strictly", async () => {
  const input = await fixture(), before = JSON.stringify(input);
  input.authored.tables["table-1"].range.end.row = 10_000;
  // Blank rows past the column's used extent cost nothing: the limit is below what the used rows cost.
  const limited = {...options, calculationLimits: {maxCellReads: 16}};
  const result = importWorkbookRuntime({...input, reconcileTables: ["table-1"]}, limited, () => {});
  expect(result.status).toBe("loaded");
  if (result.status !== "loaded") return;
  try {
    expect(result.report).toMatchObject({resourceErrors: 1, changedCells: 0, samples: [{sheetId, row: 3, col: 1, reason: "resourceLimit"}]});
    expect(result.runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.value).toMatchObject({kind: "error", type: "#CALC!"});
    const reloaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(result.runtime.snapshot().document())), limited, () => {});
    expect(reloaded.status).toBe("loaded");
    if (reloaded.status === "loaded") reloaded.runtime.dispose();
  } finally {result.runtime.dispose();}
  input.authored.tables["table-1"].range.end.row = 3;
  expect(JSON.stringify(input)).toBe(before);
});
