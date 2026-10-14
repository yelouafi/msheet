import {expect, it, vi} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {planDocumentFormulaCalculation} from "../prepare-document-formula-calculation";
import {createFormulaEnvironment} from "../formula-environment";
import {createCommandBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import {PackedGraphCodec} from "../internal/packed-graph";
import {FormulaProgramCompiler} from "../internal/formula-program-compiler";
import * as programStorage from "../internal/stored-formula-program";
import {InitialReadIndexBuilder} from "../internal/read-index";
import type {FormulaProgram} from "../model/formula-program";

it.each(["finish", "return", "throw"])("releases scalar source ASTs during suspended cycle preparation and closes its compiler on %s", async method => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const runtime = new WorkbookRuntime({rows: 300, cols: 1}, error => {throw error;});
  let plan: ReturnType<typeof planDocumentFormulaCalculation> | undefined;
  const asts: WeakRef<object>[] = []; let decoded = 0, indexStarted = false;
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes:
      Array.from({length: 300}, (_, row) => ({row, col: 0, input: `=A${row + 1}+1`})),
    })).status).toBe("committed");
    const state = runtime.read().state, capture = PackedGraphCodec.prototype.capture,
      materialize = programStorage.createProgramMaterializer, finishIndex = InitialReadIndexBuilder.prototype.planFinish;
    const captureSpy = vi.spyOn(PackedGraphCodec.prototype, "capture").mockImplementation(function (this: PackedGraphCodec<unknown>, value) {
      const program = value as FormulaProgram;
      if (program?.kind === "compiled" && program.ast) asts.push(new WeakRef(program.ast));
      return capture.call(this, value);
    });
    vi.spyOn(programStorage, "createProgramMaterializer").mockImplementation(() => {
      const reader = materialize(); return {clear: () => reader.clear(), read: root => {decoded++; return reader.read(root);}};
    });
    const indexSpy = vi.spyOn(InitialReadIndexBuilder.prototype, "planFinish").mockImplementation(function (this: InitialReadIndexBuilder) {
      indexStarted = true; return finishIndex.call(this);
    });
    const close = vi.spyOn(FormulaProgramCompiler.prototype, "close");
    plan = planDocumentFormulaCalculation(state, createFormulaEnvironment([]), DEFAULT_CALCULATION_LIMITS,
      createCommandBudget(DEFAULT_CALCULATION_LIMITS), state.calculation.formulaEvaluations);
    let step = plan.next(); while (!step.done && !indexStarted) step = plan.next();
    expect(indexStarted).toBe(true); expect(step.done).toBe(false);
    expect(decoded).toBe(0); expect(asts.length).toBeGreaterThan(0); expect(close).not.toHaveBeenCalled();
    captureSpy.mockClear(); indexSpy.mockClear();
    for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
    for (const ast of asts) expect(ast.deref()).toBeUndefined();
    if (method === "finish") {
      while (!step.done) step = plan.next();
      if (step.value.status !== "prepared") throw Error(`Unexpected ${step.value.status}`);
      expect(step.value.state.calculation.programs["sheet-1"]).not.toBeNull();
    } else if (method === "return") plan.return(undefined as never);
    else expect(() => plan!.throw(Error("cancel compilation"))).toThrow("cancel compilation");
    expect(close).toHaveBeenCalledTimes(1); expect(plan.next().done).toBe(true);
    expect(runtime.read().state).toBe(state);
    expect(runtime.snapshot().cell("sheet-1", {row: 299, col: 0})?.value).toMatchObject({kind: "error", type: "#CYCLE!"});
  } finally {plan?.return(undefined as never); vi.restoreAllMocks(); runtime.dispose();}
});
