import {describe, expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, startLoadWorkbookRuntime, validateWorkbookDocument} from "../index";

const packs = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const SUM_LIMITS = {maxCellReads: 120, maxMaterializedCells: 120};
const sum = (row: number) => ({row, col: 1, input: "=SUM(A1:A50)"});

/** Three formulas that each cost about half of the per-command budget: every
 * one was admitted by its own edit, together they exceed any single command. */
async function expensiveFormulaDocument() {
  const runtime = createWorkbookRuntime({...packs, calculationLimits: SUM_LIMITS}, error => {throw error;});
  const values = Array.from({length: 50}, (_, row) => ({row, col: 0, input: String(row + 1)}));
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: values})).status).toBe("committed");
  for (const row of [0, 1, 2]) expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [sum(row)]})).status).toBe("committed");
  const document = runtime.snapshot().document();
  runtime.dispose();
  return document;
}

describe("per-formula load accounting", () => {
  it("loads formulas that each fit a command budget even though together they exceed it", async () => {
    const document = await expensiveFormulaDocument();
    const loaded = loadWorkbookRuntime(document, {...packs, calculationLimits: SUM_LIMITS}, error => {throw error;});
    if (loaded.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(loaded)}`);
    const snapshot = loaded.runtime.snapshot();
    expect([0, 1, 2].map(row => snapshot.cell("sheet-1", {row, col: 1})?.value)).toEqual(Array(3).fill({kind: "number", value: 1275}));
    expect(snapshot.document()).toEqual(document);
    loaded.runtime.dispose();
  });

  it("a document whose single formula exceeds a per-formula limit is rejected by a strict load and opens with #CALC! when recomputing", async () => {
    const document = await expensiveFormulaDocument();
    for (const limits of [{maxCellReads: 49}, {maxMaterializedCells: 49}]) {
      expect(loadWorkbookRuntime(document, {...packs, calculationLimits: limits}, error => {throw error;}))
        .toMatchObject({status: "rejected", code: "invalidDocument", message: "Saved results disagree with recalculation: 3 cell result(s)."});
      const recomputed = loadWorkbookRuntime(document, {...packs, calculationLimits: limits, resultAgreement: "recompute"}, error => {throw error;});
      if (recomputed.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(recomputed)}`);
      expect([0, 1, 2].map(row => recomputed.runtime.snapshot().cell("sheet-1", {row, col: 1})?.value)).toEqual(Array(3).fill({kind: "error", type: "#CALC!"}));
      expect(recomputed.report).toMatchObject({resourceErrors: 3, changedCells: 3});
      recomputed.runtime.dispose();
      expect(validateWorkbookDocument(document, {...packs, calculationLimits: limits})).toMatchObject({status: "rejected", code: "invalidDocument"});
    }
  });

  it("rejects a formula exceeding the expression step limit", async () => {
    const runtime = createWorkbookRuntime({...packs, calculationLimits: {maxExpressionSteps: 1000}}, error => {throw error;});
    const values = Array.from({length: 50}, (_, row) => ({row, col: 0, input: String(row + 1)}));
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [...values, {row: 0, col: 1, input: "=SUM(A1:A50*2)"}]});
    const document = runtime.snapshot().document();
    expect(loadWorkbookRuntime(document, {...packs, calculationLimits: {maxExpressionSteps: 1}}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(loadWorkbookRuntime(document, {...packs, calculationLimits: {maxExpressionSteps: 1000}}, () => {}).status).toBe("loaded");
  });

  it("rejects an array result larger than the array limit", async () => {
    const runtime = createWorkbookRuntime(packs, error => {throw error;});
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=SEQUENCE(10,10)"}]});
    const document = runtime.snapshot().document();
    expect(loadWorkbookRuntime(document, {...packs, calculationLimits: {maxArrayCells: 99}}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(loadWorkbookRuntime(document, {...packs, calculationLimits: {maxArrayCells: 100}}, () => {}).status).toBe("loaded");
  });
});

describe("cooperative cancellable load", () => {
  async function document() {
    const runtime = createWorkbookRuntime({rows: 600, cols: 2}, error => {throw error;});
    const writes = Array.from({length: 600}, (_, row) => [{row, col: 0, input: String(row)}, {row, col: 1, input: `=A${row + 1}*2`}]).flat();
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
    const result = runtime.snapshot().document();
    runtime.dispose();
    return result;
  }

  it("yields to the host scheduler between steps and loads the same workbook as the synchronous path", async () => {
    const input = await document();
    let yields = 0;
    const load = startLoadWorkbookRuntime(input, {preparationScheduler: async () => {yields++;}}, error => {throw error;});
    const outcome = await load.result;
    if (outcome.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(outcome)}`);
    expect(yields).toBeGreaterThan(10);
    const sync = loadWorkbookRuntime(input, {}, () => {});
    if (sync.status !== "loaded") throw new Error("sync load rejected");
    expect(outcome.runtime.snapshot().document()).toEqual(sync.runtime.snapshot().document());
    expect(outcome.runtime.snapshot().cell("sheet-1", {row: 599, col: 1})?.value).toEqual({kind: "number", value: 1198});
    outcome.runtime.dispose(); sync.runtime.dispose();
  });

  it("cancelling from outside while the host's pause never settles still settles the load as cancelled", async () => {
    const input = await document();
    let yields = 0;
    const load = startLoadWorkbookRuntime(input, {preparationScheduler: () => (++yields === 5 ? new Promise<void>(() => {}) : Promise.resolve())},
      error => {throw error;});
    await vi.waitFor(() => expect(yields).toBe(5));
    load.cancel();
    const outcome = await load.result;
    expect(outcome).toEqual({status: "rejected", code: "loadCancelled", message: "Workbook loading was cancelled."});
    expect(Object.keys(outcome).sort()).toEqual(["code", "message", "status"]);
    expect(yields).toBe(5);
  });

  it("cancelling inside the scheduler itself, with a pause that never settles, settles the load as cancelled", async () => {
    const input = await document();
    let yields = 0, cancel: (() => void) | undefined;
    const load = startLoadWorkbookRuntime(input, {preparationScheduler: () => {
      if (++yields < 5) return Promise.resolve();
      cancel?.();
      return new Promise<void>(() => {});
    }}, error => {throw error;});
    cancel = load.cancel;
    await vi.waitFor(() => expect(yields).toBe(5));
    expect(await load.result).toEqual({status: "rejected", code: "loadCancelled", message: "Workbook loading was cancelled."});
    expect(yields).toBe(5);
  });

  it("settles a load cancelled before it starts as cancelled", async () => {
    const input = await document();
    const load = startLoadWorkbookRuntime(input, {preparationScheduler: async () => {}}, error => {throw error;});
    load.cancel();
    expect(await load.result).toMatchObject({status: "rejected", code: "loadCancelled"});
  });

  it("reports a rejected document as an ordinary rejection", async () => {
    const outcome = await startLoadWorkbookRuntime({sheets: {}}, {preparationScheduler: async () => {}}, () => {}).result;
    expect(outcome).toMatchObject({status: "rejected", code: "invalidDocument"});
  });

  it("settles a load cancelled after preparation finished as cancelled, without a runtime", async () => {
    const input = await document();
    const load = startLoadWorkbookRuntime(input, {}, error => {throw error;});
    load.cancel();
    const outcome = await load.result;
    expect(outcome).toEqual({status: "rejected", code: "loadCancelled", message: "Workbook loading was cancelled."});
  });

  it("reports a cancellation during a yield with the same outcome", async () => {
    const input = await document();
    let cancel: (() => void) | undefined;
    const load = startLoadWorkbookRuntime(input, {preparationScheduler: async () => {cancel?.();}}, error => {throw error;});
    cancel = load.cancel;
    expect(await load.result).toEqual({status: "rejected", code: "loadCancelled", message: "Workbook loading was cancelled."});
  });

  it("passes a failing host scheduler's error through instead of reporting a cancellation", async () => {
    const input = await document();
    const load = startLoadWorkbookRuntime(input, {preparationScheduler: async () => {throw new Error("scheduler failed");}}, error => {throw error;});
    await expect(load.result).rejects.toThrow("scheduler failed");
  });

  it("returns a frozen facade and gives the loaded runtime the host scheduler for later commands", async () => {
    const input = await document();
    let yields = 0;
    const outcome = await startLoadWorkbookRuntime(input, {preparationScheduler: async () => {yields++;}}, error => {throw error;}).result;
    if (outcome.status !== "loaded") throw new Error("Rejected");
    expect(Object.isFrozen(outcome.runtime)).toBe(true);
    const afterLoad = yields;
    const writes = Array.from({length: 300}, (_, row) => ({row, col: 0, input: String(row * 2)}));
    expect((await outcome.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
    expect(yields).toBeGreaterThan(afterLoad);
    outcome.runtime.dispose();
  });

  it("requires an observer error reporter", () => {
    expect(() => startLoadWorkbookRuntime({}, {}, undefined as never)).toThrow(TypeError);
  });

  it("rejects chained formulas deeper than the dynamic depth limit", async () => {
    const runtime = createWorkbookRuntime({...packs, rows: 20, cols: 3}, error => {throw error;});
    const chain = Array.from({length: 6}, (_, row) => ({row, col: 1, input: row === 5 ? "1" : `=INDIRECT("B${row + 2}")+1`}));
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: chain})).status).toBe("committed");
    const document = runtime.snapshot().document();
    const at = (maxDynamicDepth: number) => loadWorkbookRuntime(document, {...packs, calculationLimits: {maxDynamicDepth}}, () => {});
    expect(at(5).status).toBe("loaded");
    expect(at(4)).toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxDynamicDepth"});
  });
});

