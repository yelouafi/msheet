import {describe, expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK as reference} from "@msheet/formula-pack-reference";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {strictReload} from "./helpers/strict-reload";

// What a formula is charged must not depend on which formula was evaluated before it (cache warmth), or a live
// result and the result of reloading the same document would differ.

const sheetId = "sheet-1", formulaFunctionPacks = [reference, aggregates];
const CALC = {kind: "error", type: "#CALC!"};
const E1 = {row: 0, col: 8, input: '=GETPIVOTDATA("Sum",E1)'};
const E2 = {row: 1, col: 8, input: '=GETPIVOTDATA("Sum",E1)+SUM({1,2,3})'};

/** A manual Pivot summing East = 3 and West = 7, saved under default limits. */
async function pivotDocument() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Sales"},
    {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"}, {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "7"}]});
  await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "total", sourceFieldId: "sales", caption: "Sum", summarizeBy: "sum"}]}});
  return JSON.parse(JSON.stringify(runtime.snapshot().document()));
}
const open = (document: unknown, calculationLimits: object) => {
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {formulaFunctionPacks, calculationLimits}, error => {throw error;});
  if (loaded.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(loaded)}`);
  return loaded.runtime;
};

describe("a Pivot lookup shared by the formulas of one calculation", () => {
  const calculationLimits = {maxMaterializedCells: 10};
  const e = (runtime: ReturnType<typeof open>, row: number) => runtime.snapshot().cell(sheetId, {row, col: 8})?.value;

  it("charges its construction to every formula that uses it: entered one after the other or together, E2 is #CALC! and a strict reload agrees", async () => {
    const document = await pivotDocument();
    const sequential = open(document, calculationLimits), together = open(document, calculationLimits);
    try {
      expect((await sequential.execute({kind: "cells.write", sheetId, writes: [E1]})).status).toBe("committed");
      expect(e(sequential, 0)).toEqual({kind: "number", value: 10});
      expect((await sequential.execute({kind: "cells.write", sheetId, writes: [E2]})).status).toBe("committed");
      expect((await together.execute({kind: "cells.write", sheetId, writes: [E1, E2]})).status).toBe("committed");
      for (const runtime of [sequential, together]) {
        expect([e(runtime, 0), e(runtime, 1)]).toEqual([{kind: "number", value: 10}, expect.objectContaining(CALC)]);
        const reloaded = strictReload(runtime, {formulaFunctionPacks, calculationLimits}, [{sheetId, row: 0, col: 8}, {sheetId, row: 1, col: 8}]);
        expect(reloaded.values).toEqual([{kind: "number", value: 10}, CALC]);
        expect(reloaded.report).toMatchObject({resourceErrors: 1, changedCells: 0});
      }
      expect(sequential.snapshot().document().results.cells).toEqual(together.snapshot().document().results.cells);
    } finally { sequential.dispose(); together.dispose(); }
  });

  it("fits both formulas under a limit that holds each of them", async () => {
    const roomy = {maxMaterializedCells: 14};
    const runtime = open(await pivotDocument(), roomy);
    try {
      await runtime.execute({kind: "cells.write", sheetId, writes: [E1]});
      await runtime.execute({kind: "cells.write", sheetId, writes: [E2]});
      expect([e(runtime, 0), e(runtime, 1)]).toEqual([{kind: "number", value: 10}, {kind: "number", value: 16}]);
      expect(strictReload(runtime, {formulaFunctionPacks, calculationLimits: roomy}).report).toMatchObject({resourceErrors: 0, changedCells: 0});
    } finally { runtime.dispose(); }
  });
});

describe("the calculation semantics stamp", () => {
  it("tells a document saved by the earlier cost accounting that a result changed under the same limits", async () => {
    const calculationLimits = {maxMaterializedCells: 10};
    // Saved under default limits (E2 = 16), stamped 1: the lookup used to be charged only to the first formula that built it.
    const document = await pivotDocument();
    const loaded = open(document, {});
    await loaded.execute({kind: "cells.write", sheetId, writes: [E1, E2]});
    const saved = JSON.parse(JSON.stringify(loaded.snapshot().document()));
    loaded.dispose();
    expect(saved.results.cells[sheetId].find((cell: {row: number; col: number}) => cell.row === 1 && cell.col === 8).data.value).toEqual({kind: "number", value: 16});
    saved.results.evaluation.calculationSemantics = 1;
    const reopened = loadWorkbookRuntime(saved, {formulaFunctionPacks, calculationLimits, resultAgreement: "recompute"}, error => {throw error;});
    if (reopened.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(reopened)}`);
    try {
      expect(reopened.report).toMatchObject({semanticsChanged: true, savedSemantics: 1, changedCells: 1, resourceErrors: 1});
      expect(reopened.runtime.snapshot().cell(sheetId, {row: 1, col: 8})?.value).toMatchObject(CALC);
    } finally { reopened.runtime.dispose(); }
  });
});

describe("each replayed charge of the Pivot lookup is observable", () => {
  // The same Pivot; I1 builds the lookup, I2 reuses it and adds 29 reads of its own.
  const I1 = {row: 0, col: 9, input: '=GETPIVOTDATA("Sum",E1)'};
  const I2 = {row: 1, col: 9, input: '=GETPIVOTDATA("Sum",E1)+SUM(B1:B29)'};
  const cell = (runtime: ReturnType<typeof open>, row: number) => runtime.snapshot().cell(sheetId, {row, col: 9})?.value;

  async function enter(calculationLimits: object, together: boolean) {
    const runtime = open(await pivotDocument(), calculationLimits);
    if (together) await runtime.execute({kind: "cells.write", sheetId, writes: [I1, I2]});
    else { await runtime.execute({kind: "cells.write", sheetId, writes: [I1]}); await runtime.execute({kind: "cells.write", sheetId, writes: [I2]}); }
    return runtime;
  }

  it.each([true, false])("charges the construction field reads on every use (together: %s)", async together => {
    const calculationLimits = {maxCellReads: 30};
    const runtime = await enter(calculationLimits, together);
    try {
      expect([cell(runtime, 0), cell(runtime, 1)]).toEqual([{kind: "number", value: 10}, expect.objectContaining(CALC)]);
      const reloaded = strictReload(runtime, {formulaFunctionPacks, calculationLimits}, [{sheetId, row: 0, col: 9}, {sheetId, row: 1, col: 9}]);
      expect(reloaded.values).toEqual([{kind: "number", value: 10}, CALC]);
      expect(reloaded.report).toMatchObject({resourceErrors: 1, changedCells: 0});
    } finally { runtime.dispose(); }
  });
});

describe("the dependency edges of the Pivot lookup are charged on each use", () => {
  it("makes a formula with two lookups cost twice the construction edges: #CALC! at 15 edges, 8 for one lookup", async () => {
    const calculationLimits = {maxDependencyEdges: 15};
    const runtime = open(await pivotDocument(), calculationLimits);
    try {
      await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 9, input: '=GETPIVOTDATA("Sum",E1)'}]});
      await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 9, input: '=GETPIVOTDATA("Sum",E1)+GETPIVOTDATA("Sum",E1)'}]});
      expect([runtime.snapshot().cell(sheetId, {row: 0, col: 9})?.value, runtime.snapshot().cell(sheetId, {row: 1, col: 9})?.value])
        .toEqual([{kind: "number", value: 10}, expect.objectContaining(CALC)]);
      const reloaded = strictReload(runtime, {formulaFunctionPacks, calculationLimits}, [{sheetId, row: 1, col: 9}]);
      expect(reloaded.values).toEqual([CALC]);
      expect(reloaded.report).toMatchObject({resourceErrors: 1, changedCells: 0});
    } finally { runtime.dispose(); }
  });
});
