import {describe, expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, startLoadWorkbookRuntime, type WorkbookRuntime} from "../index";

// Resource errors stay scoped to exactly one cell formula's evaluation.
const packs = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
type Doc = any;
const json = <T>(value: T): T => JSON.parse(JSON.stringify(value));
const value = (runtime: WorkbookRuntime, row: number, col: number) => runtime.snapshot().cell("sheet-1", {row, col})?.value;
const CALC = {kind: "error", type: "#CALC!"};
const ones = Array.from({length: 50}, (_, row) => ({row, col: 2, input: "1"}));
async function build(writes: {row: number; col: number; input: string}[]) {
  const runtime = createWorkbookRuntime({rows: 60, cols: 8, ...packs}, error => {throw error;});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
  const document = json(runtime.snapshot().document()) as Doc;
  runtime.dispose();
  return document;
}
const LOW = {...packs, calculationLimits: {maxCellReads: 10}};
function recompute(document: Doc, options: object = LOW) {
  const outcome = loadWorkbookRuntime(json(document), {...options, resultAgreement: "recompute"}, error => {throw error;});
  if (outcome.status !== "loaded") throw new Error(`Recompute rejected: ${JSON.stringify(outcome)}`);
  return outcome;
}

describe("a nested evaluation does not inherit the outer formula's limit", () => {
  it("INDIRECT fallback inside an over-limit IFERROR still calculates the other cell", async () => {
    const document = await build([...ones, {row: 0, col: 0, input: '=IFERROR(SUM(C1:C50),INDIRECT("B1"))'}, {row: 0, col: 1, input: "=7"}]);
    const loaded = recompute(document);
    expect(value(loaded.runtime, 0, 0)).toMatchObject(CALC);
    expect(value(loaded.runtime, 0, 1)).toEqual({kind: "number", value: 7});
    expect(loaded.report).toMatchObject({resourceErrors: 1, changedCells: 1});
    const saved = json(loaded.runtime.snapshot().document());
    const again = recompute(saved);
    expect(value(again.runtime, 0, 1)).toEqual({kind: "number", value: 7});
    expect(again.report).toMatchObject({resourceErrors: 1, changedCells: 0});
    const cooperative = await startLoadWorkbookRuntime(json(document), {...LOW, resultAgreement: "recompute"}, error => {throw error;}).result;
    if (cooperative.status !== "loaded") throw new Error("rejected");
    expect(cooperative.report).toEqual(loaded.report);
    expect(value(cooperative.runtime, 0, 1)).toEqual({kind: "number", value: 7});
  });
});

describe("a cycle member's second evaluation", () => {
  it("is a resource error of that cell, not a rejected load", async () => {
    const document = await build([...ones, {row: 0, col: 0, input: "=IF(ISERROR(A1),SUM(C1:C50),SEQUENCE(3))"}, {row: 0, col: 1, input: "=A1"}]);
    expect(loadWorkbookRuntime(json(document), LOW, () => {})).toMatchObject({status: "rejected", code: "calculationLimit"});
    const loaded = recompute(document);
    expect(value(loaded.runtime, 0, 0)).toMatchObject(CALC);
    expect(value(loaded.runtime, 1, 0)).toBeUndefined();
    expect(value(loaded.runtime, 2, 0)).toBeUndefined();
    // The cell that reads the cycle member keeps the engine's #CYCLE! for readers of a cycle member.
    expect(value(loaded.runtime, 0, 1)).toMatchObject({kind: "error", type: "#CYCLE!"});
    expect(loaded.report).toMatchObject({resourceErrors: 1, changedCells: 3, droppedClaimCells: 0});
    expect(loaded.report.samples[0]).toEqual({sheetId: "sheet-1", row: 0, col: 0, reason: "resourceLimit"});
    const again = recompute(json(loaded.runtime.snapshot().document()));
    expect(again.report).toMatchObject({resourceErrors: 1, changedCells: 0});
    expect(value(again.runtime, 0, 0)).toMatchObject(CALC);
    expect(value(again.runtime, 1, 0)).toBeUndefined();
  });
});

describe("a resource error that a later settle pass recovers from", () => {
  it("is no longer recorded once the filter hides the rows the formula needed", async () => {
    const runtime = createWorkbookRuntime({rows: 60, cols: 8, ...packs}, error => {throw error;});
    const values = Array.from({length: 50}, (_, row) => ({row, col: 4, input: "1"}));
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [...values, {row: 0, col: 1, input: "Amount"}, {row: 1, col: 1, input: "3"},
      {row: 0, col: 2, input: "=IF(SUBTOTAL(103,B2:B2)=1,SUM(E1:E50),0)"}]})).status).toBe("committed");
    const set = await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, hasHeaders: true,
      range: {start: {row: 0, col: 1}, end: {row: 1, col: 1}}, criteria: {1: {type: "greaterThan", value: 5}}});
    expect(set.status).toBe("committed");
    const document = json(runtime.snapshot().document()) as Doc;
    runtime.dispose();
    document.results.filteredRows["sheet-1"] = {};
    const loaded = recompute(document);
    expect(value(loaded.runtime, 0, 2)).toEqual({kind: "number", value: 0});
    expect(loaded.report).toMatchObject({resourceErrors: 0, changedFilterRows: 1});
    expect(loaded.report.samples.filter(sample => sample.reason === "resourceLimit")).toHaveLength(0);
  });
});
