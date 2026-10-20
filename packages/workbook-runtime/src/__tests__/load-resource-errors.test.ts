import {describe, expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {validateWorkbookDocument} from "../validate-workbook-document";
import {CALCULATION_SEMANTICS_VERSION, createWorkbookRuntime, loadWorkbookRuntime, startLoadWorkbookRuntime, type WorkbookRuntime} from "../index";

// A formula that exceeds a calculation limit while a document loads shows #CALC! and is counted as a resource
// error; a strict load accepts a saved #CALC! that recomputation agrees with. Live commands do the same
// (live-resource-errors.test.ts). The stamp tells an engine change from an unexpected disagreement.

const packs = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const SUM_LIMITS = {maxCellReads: 120, maxMaterializedCells: 120};
type Doc = any;
const json = <T>(value: T): T => JSON.parse(JSON.stringify(value));
const value = (runtime: WorkbookRuntime, row: number, col: number) => runtime.snapshot().cell("sheet-1", {row, col})?.value;
const CALC = {kind: "error", type: "#CALC!"};

/** A1:A50 hold 1..50; B1 sums them (50 cell reads), C1 and D1 read B1, F1 is an ordinary empty FILTER (#CALC!). */
async function fixture(extra: {row: number; col: number; input: string}[] = []) {
  const runtime = createWorkbookRuntime({rows: 60, cols: 8, ...packs, calculationLimits: SUM_LIMITS}, error => {throw error;});
  const writes = [...Array.from({length: 50}, (_, row) => ({row, col: 0, input: String(row + 1)})),
    {row: 0, col: 1, input: "=SUM(A1:A50)"}, {row: 0, col: 2, input: "=B1+1"}, {row: 0, col: 3, input: "=ISERROR(B1)"},
    {row: 0, col: 5, input: "=FILTER(A1:A3,A1:A3>1000)"}, ...extra];
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
  const document = json(runtime.snapshot().document());
  runtime.dispose();
  return document as Doc;
}
const LOW = {...packs, calculationLimits: {maxCellReads: 49}};
function recompute(document: Doc, options: object = LOW) {
  const outcome = loadWorkbookRuntime(json(document), {...options, resultAgreement: "recompute"}, error => {throw error;});
  if (outcome.status !== "loaded") throw new Error(`Recompute rejected: ${JSON.stringify(outcome)}`);
  return outcome;
}

describe("formulas over a calculation limit on load", () => {
  it("shows #CALC!, computes dependents from it and reports the address", async () => {
    const document = await fixture();
    const loaded = recompute(document);
    expect(value(loaded.runtime, 0, 1)).toMatchObject(CALC);
    expect(value(loaded.runtime, 0, 2)).toMatchObject(CALC);
    expect(value(loaded.runtime, 0, 3)).toBe(true);
    expect(value(loaded.runtime, 0, 0)).toEqual({kind: "number", value: 1});
    // The ordinary empty FILTER result is #CALC! too, but it was not a resource error.
    expect(value(loaded.runtime, 0, 5)).toMatchObject(CALC);
    expect(loaded.report).toEqual({changedCells: 3, changedFilterRows: 0, changedPivots: 0, droppedClaimCells: 0, resourceErrors: 1,
      samples: [{sheetId: "sheet-1", row: 0, col: 1, reason: "resourceLimit"}, {sheetId: "sheet-1", row: 0, col: 2, reason: "changed"},
        {sheetId: "sheet-1", row: 0, col: 3, reason: "changed"}],
      semanticsChanged: false, savedSemantics: CALCULATION_SEMANTICS_VERSION});
  });

  it("is rejected by a strict load", async () => {
    const document = await fixture();
    expect(loadWorkbookRuntime(json(document), LOW, error => {throw error;}))
      .toMatchObject({status: "rejected", code: "invalidDocument", message: "Saved results disagree with recalculation: 3 cell result(s)."});
    expect(loadWorkbookRuntime(json(document), {...LOW, resultAgreement: "strict"}, error => {throw error;}).status).toBe("rejected");
    expect(loadWorkbookRuntime(json(document), {...packs, calculationLimits: {maxCellReads: 50}}, error => {throw error;}).status).toBe("loaded");
  });

  it("is rejected by the other per-formula limits in strict mode and shown as #CALC! in recompute mode", async () => {
    const runtime = createWorkbookRuntime({rows: 60, cols: 8, ...packs}, error => {throw error;});
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      ...Array.from({length: 50}, (_, row) => ({row, col: 0, input: String(row + 1)})),
      {row: 0, col: 1, input: "=SUM(A1:A50*2)"}, {row: 0, col: 2, input: "=SEQUENCE(10,1)"}, {row: 20, col: 3, input: "=SEQUENCE(2,2)"}]});
    const document = json(runtime.snapshot().document());
    // [limit, first over-limit address, resource errors]: the step limit also stops SEQUENCE(10,1) and SEQUENCE(2,2).
    for (const [limits, address, count] of [[{maxMaterializedCells: 49}, [0, 1], 1], [{maxExpressionSteps: 1}, [0, 1], 3], [{maxArrayCells: 3}, [0, 1], 3]] as const) {
      expect(loadWorkbookRuntime(json(document), {...packs, calculationLimits: limits}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
      const loaded = recompute(document, {...packs, calculationLimits: limits});
      expect(value(loaded.runtime, address[0], address[1])).toMatchObject(CALC);
      expect(loaded.report.resourceErrors).toBe(count);
      expect(loaded.report.samples[0]).toEqual({sheetId: "sheet-1", row: address[0], col: address[1], reason: "resourceLimit"});
    }
  });

  it("an over-limit spill anchor shows #CALC!, does not spill and holds no claim", async () => {
    const runtime = createWorkbookRuntime({rows: 20, cols: 6, ...packs}, error => {throw error;});
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=SEQUENCE(10,1)"}]})).status).toBe("committed");
    const document = json(runtime.snapshot().document());
    const loaded = recompute(document, {...packs, calculationLimits: {maxArrayCells: 9}});
    expect(value(loaded.runtime, 0, 0)).toMatchObject(CALC);
    for (let row = 1; row < 10; row++) expect(loaded.runtime.snapshot().cell("sheet-1", {row, col: 0})).toBeUndefined();
    expect(loaded.report).toMatchObject({resourceErrors: 1, changedCells: 10});
    expect(loaded.report.samples).toHaveLength(10);
    expect(loaded.report.samples[0]).toEqual({sheetId: "sheet-1", row: 0, col: 0, reason: "resourceLimit"});
    expect(loaded.report.samples[1]).toEqual({sheetId: "sheet-1", row: 1, col: 0, reason: "changed"});
    const saved = json(loaded.runtime.snapshot().document());
    expect(saved.results.cells["sheet-1"]).toHaveLength(1);
    expect(saved.results.cells["sheet-1"][0].data.spill).toBeUndefined();
    // The same document under the default limits spills again; the CALC anchor left nothing behind to block it.
    const restored = loadWorkbookRuntime(saved, {...packs, resultAgreement: "recompute"}, () => {});
    if (restored.status !== "loaded") throw new Error("rejected");
    expect(value(restored.runtime, 9, 0)).toEqual({kind: "number", value: 10});
    expect(restored.report).toMatchObject({resourceErrors: 0, changedCells: 10});
  });

  it("a saved #CALC! reopened under the same limits agrees with the saved value but still counts as a resource error", async () => {
    const first = recompute(await fixture());
    const saved = json(first.runtime.snapshot().document());
    const again = recompute(saved);
    expect(value(again.runtime, 0, 1)).toMatchObject(CALC);
    expect(again.report).toEqual({changedCells: 0, changedFilterRows: 0, changedPivots: 0, droppedClaimCells: 0, resourceErrors: 1,
      samples: [{sheetId: "sheet-1", row: 0, col: 1, reason: "resourceLimit"}], semanticsChanged: false, savedSemantics: CALCULATION_SEMANTICS_VERSION});
    // Strict agrees with a saved #CALC! that recomputes to #CALC!: the resource error is informational.
    const strict = loadWorkbookRuntime(json(saved), LOW, error => {throw error;});
    if (strict.status !== "loaded") throw new Error(`Strict rejected: ${JSON.stringify(strict)}`);
    expect(strict.report).toMatchObject({resourceErrors: 1, changedCells: 0, changedFilterRows: 0, changedPivots: 0, droppedClaimCells: 0,
      samples: [{sheetId: "sheet-1", row: 0, col: 1, reason: "resourceLimit"}]});
    const cooperativeStrict = await startLoadWorkbookRuntime(json(saved), LOW, error => {throw error;}).result;
    if (cooperativeStrict.status !== "loaded") throw new Error(`Strict rejected: ${JSON.stringify(cooperativeStrict)}`);
    expect(cooperativeStrict.report).toEqual(strict.report);
    cooperativeStrict.runtime.dispose();
    expect(value(strict.runtime, 0, 1)).toMatchObject(CALC);
    strict.runtime.dispose();
    // Under roomy limits the formula recovers and the report shows no resource error.
    const recovered = recompute(saved, packs);
    expect(value(recovered.runtime, 0, 1)).toEqual({kind: "number", value: 1275});
    expect(recovered.report).toMatchObject({resourceErrors: 0, changedCells: 3});
  });

  it("strict: one saved value that recomputes to #CALC! is exactly one changed cell, and a saved #CALC! agrees", async () => {
    const runtime = createWorkbookRuntime({rows: 60, cols: 8, ...packs, calculationLimits: SUM_LIMITS}, error => {throw error;});
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      ...Array.from({length: 50}, (_, row) => ({row, col: 0, input: String(row + 1)})), {row: 0, col: 1, input: "=SUM(A1:A50)"}]});
    const document = json(runtime.snapshot().document());
    runtime.dispose();
    expect(loadWorkbookRuntime(json(document), LOW, () => {}))
      .toMatchObject({status: "rejected", code: "invalidDocument", message: "Saved results disagree with recalculation: 1 cell result(s)."});
    const recomputed = recompute(document);
    expect(recomputed.report).toMatchObject({resourceErrors: 1, changedCells: 1});
    const reopened = loadWorkbookRuntime(json(recomputed.runtime.snapshot().document()), LOW, error => {throw error;});
    if (reopened.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(reopened)}`);
    expect(reopened.report).toMatchObject({resourceErrors: 1, changedCells: 0,
      samples: [{sheetId: "sheet-1", row: 0, col: 1, reason: "resourceLimit"}]});
    expect(validateWorkbookDocument(recomputed.runtime.snapshot().document(), LOW).status).toBe("validated");
  });

  it("the cooperative load returns the same report", async () => {
    const document = await fixture();
    const direct = recompute(document);
    const cooperative = await startLoadWorkbookRuntime(json(document), {...LOW, resultAgreement: "recompute"}, error => {throw error;}).result;
    if (cooperative.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(cooperative)}`);
    expect(cooperative.report).toEqual(direct.report);
    expect(cooperative.report.resourceErrors).toBe(1);
    expect(value(cooperative.runtime, 0, 1)).toMatchObject(CALC);
  });

  it("a live edit that exceeds the limit commits as #CALC! under the same limits, and editing an input of the #CALC! cell recalculates it", async () => {
    const loaded = recompute(await fixture());
    const outcome = await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "=SUM(A1:A50)"}]});
    expect(outcome.status).toBe("committed");
    expect(value(loaded.runtime, 1, 1)).toMatchObject(CALC);
    const edit = await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 3, col: 0, input: "100"}]});
    expect(edit.status).toBe("committed");
    expect(value(loaded.runtime, 3, 0)).toEqual({kind: "number", value: 100});
    expect(value(loaded.runtime, 0, 1)).toMatchObject(CALC);
    const reopened = loadWorkbookRuntime(json(loaded.runtime.snapshot().document()), LOW, error => {throw error;});
    if (reopened.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(reopened)}`);
    expect(reopened.report).toMatchObject({resourceErrors: 2, changedCells: 0});
  });

  it("a limit outside a cell formula keeps rejecting the load in both modes", async () => {
    const runtime = createWorkbookRuntime({rows: 20, cols: 3, ...packs}, error => {throw error;});
    const chain = Array.from({length: 6}, (_, row) => ({row, col: 1, input: row === 5 ? "1" : `=INDIRECT("B${row + 2}")+1`}));
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: chain});
    const document = json(runtime.snapshot().document());
    expect(loadWorkbookRuntime(json(document), {...packs, calculationLimits: {maxDynamicDepth: 4}, resultAgreement: "recompute"}, () => {}))
      .toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxDynamicDepth"});
    // A formula's static dependency ordering is not part of its evaluation scope.
    const wide = createWorkbookRuntime({rows: 40, cols: 4, ...packs}, error => {throw error;});
    await wide.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=IF(FALSE,SUM(B1:B20),1)"},
      ...Array.from({length: 20}, (_, row) => ({row, col: 1, input: "=1"}))]});
    expect(loadWorkbookRuntime(json(wide.snapshot().document()), {...packs, calculationLimits: {maxDependencyEdges: 2}, resultAgreement: "recompute"}, () => {}))
      .toMatchObject({status: "rejected", code: "calculationLimit", message: "Calculation limit exceeded: maxDependencyEdges"});
  });
});

describe("calculation semantics stamp", () => {
  const stamped = async (stamp: number | undefined) => {
    const document = await fixture();
    if (stamp === undefined) delete document.results.evaluation.calculationSemantics; else document.results.evaluation.calculationSemantics = stamp;
    return document;
  };

  it("exports the selected-read calculation stamp, which is 4", async () => {
    expect(CALCULATION_SEMANTICS_VERSION).toBe(4);
    expect((await fixture()).results.evaluation.calculationSemantics).toBe(CALCULATION_SEMANTICS_VERSION);
  });

  it("an older stamp with changed results reports semanticsChanged and the saved stamp", async () => {
    const document = await stamped(0);
    document.results.cells["sheet-1"].find((cell: Doc) => cell.row === 0 && cell.col === 1).data.value = {kind: "number", value: 7};
    const loaded = recompute(document, packs);
    expect(loaded.report).toMatchObject({semanticsChanged: true, savedSemantics: 0, changedCells: 1});
    expect(value(loaded.runtime, 0, 1)).toEqual({kind: "number", value: 1275});
  });

  it.each(["strict", "recompute"] as const)("rejects a missing stamp as invalidDocument in %s mode", async resultAgreement => {
    const loaded = loadWorkbookRuntime(await stamped(undefined), {...packs, resultAgreement}, () => {});
    if (loaded.status === "loaded") loaded.runtime.dispose();
    expect(loaded).toEqual({status: "rejected", code: "invalidDocument", message: "Invalid document calculation semantics stamp."});
  });

  it("the current stamp is not a change, and strict loading ignores the stamp", async () => {
    const loaded = recompute(await stamped(CALCULATION_SEMANTICS_VERSION), packs);
    expect(loaded.report).toMatchObject({semanticsChanged: false, savedSemantics: CALCULATION_SEMANTICS_VERSION});
    const old = await stamped(99);
    const strictLoad = loadWorkbookRuntime(json(old), packs, error => {throw error;});
    if (strictLoad.status !== "loaded") throw new Error("rejected");
    expect(strictLoad.report).toMatchObject({semanticsChanged: true, savedSemantics: 99, changedCells: 0});
  });

  it("load then export without edits writes the current stamp, not the loaded one; so does an edit", async () => {
    const loaded = recompute(await stamped(99), packs);
    expect(json(loaded.runtime.snapshot().document()).results.evaluation.calculationSemantics).toBe(CALCULATION_SEMANTICS_VERSION);
    expect((await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 5, input: "5"}]})).status).toBe("committed");
    expect(json(loaded.runtime.snapshot().document()).results.evaluation.calculationSemantics).toBe(CALCULATION_SEMANTICS_VERSION);
  });

  it("rejects an invalid stamp", async () => {
    for (const bad of [-1, 1.5, "1", null]) {
      const document = await stamped(1);
      document.results.evaluation.calculationSemantics = bad;
      expect(loadWorkbookRuntime(document, packs, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
    }
  });
});

describe("maxFormulaEvaluations is a per-formula limit on load", () => {
  it("a name reference over the limit is #CALC!: strict rejects the saved value, recompute opens it, and the export reloads strictly", async () => {
    const runtime = createWorkbookRuntime({rows: 5, cols: 5, ...packs}, error => {throw error;});
    expect((await runtime.execute({kind: "name.setFormula", name: "N", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=1"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "=N+N"}]})).status).toBe("committed");
    const document = json(runtime.snapshot().document()) as Doc;
    runtime.dispose();
    const limits = {...packs, calculationLimits: {maxFormulaEvaluations: 1}};
    expect(loadWorkbookRuntime(json(document), limits, () => {}))
      .toMatchObject({status: "rejected", code: "invalidDocument", message: "Saved results disagree with recalculation: 1 cell result(s)."});
    const recomputed = recompute(document, limits);
    expect(value(recomputed.runtime, 0, 1)).toMatchObject(CALC);
    expect(recomputed.report).toMatchObject({resourceErrors: 1, changedCells: 1});
    const exported = validateWorkbookDocument(recomputed.runtime.snapshot().document(), limits);
    if (exported.status !== "validated") throw new Error(`Rejected: ${JSON.stringify(exported)}`);
    const reopened = loadWorkbookRuntime(json(exported.document), limits, error => {throw error;});
    if (reopened.status !== "loaded") throw new Error(`Rejected: ${JSON.stringify(reopened)}`);
    expect(reopened.report).toMatchObject({resourceErrors: 1, changedCells: 0});
  });
});
