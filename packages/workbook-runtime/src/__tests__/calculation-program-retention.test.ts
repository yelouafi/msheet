import {expect, it, vi} from "vitest";
import type {ASTNode} from "@msheet/formula/ast";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {planCalculation} from "../features/calculation";
import {createFormulaEnvironment} from "../formula-environment";
import {createCommandBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import * as programStorage from "../internal/stored-formula-program";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

it("lets evicted ASTs collect while more than 128 cycle probes remain suspended", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const runtime = new WorkbookRuntime({rows: 300, cols: 1, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  let plan: ReturnType<typeof planCalculation> | undefined;
  const factory = programStorage.createProgramMaterializer, observed: WeakRef<ASTNode>[] = [], seen = new WeakSet<object>();
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes:
      Array.from({length: 300}, (_, row) => ({row, col: 0, input: `=SUM(A${row + 1})+1`})),
    })).status).toBe("committed");
    const state = runtime.read().state;
    // Observe object lifetimes without changing decoding, caching or charge
    // behavior. No call count is part of the assertion.
    vi.spyOn(programStorage, "createProgramMaterializer").mockImplementation(() => {
      const materializer = factory();
      return {clear: () => materializer.clear(), read: root => {
        const program = materializer.read(root);
        if (program.kind === "compiled" && !seen.has(program.ast)) {
          seen.add(program.ast); observed.push(new WeakRef(program.ast as ASTNode));
        }
        return program;
      }};
    });
    plan = planCalculation({sheets: state.document.sheets, names: state.document.namedRanges,
      previousVolatileFormulas: state.calculation.volatileFormulas, previousSpillAnchors: state.calculation.spillAnchors,
      previousReadIndex: state.calculation.readIndex, previousCells: state.calculation.cells,
      previousPrograms: state.calculation.programs, previousDependencies: state.calculation.dependencies,
      changes: {}, settings: state.document.settings, registry: createFormulaEnvironment(FORMULA_FUNCTION_PACKS),
      now: new Date(0), limits: DEFAULT_CALCULATION_LIMITS, budget: createCommandBudget(DEFAULT_CALCULATION_LIMITS), full: true});
    let step = plan.next();
    while (!step.done && observed.length <= 128) step = plan.next();
    expect(step.done).toBe(false); expect(observed.length).toBeGreaterThan(128);
    for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
    // These early programs have been evicted. The deferred cycle callbacks
    // are still retained by the suspended plan, so AST capture would fail here.
    expect(observed.slice(0, 16)).toHaveLength(16);
    for (const reference of observed.slice(0, 16)) expect(reference.deref()).toBeUndefined();
    expect(runtime.read().state).toBe(state);
    plan.return(undefined as never); expect(plan.next().done).toBe(true);
    expect(runtime.snapshot().cell("sheet-1", {row: 299, col: 0})?.value).toMatchObject({kind: "error", type: "#CYCLE!"});
  } finally {plan?.return(undefined as never); vi.restoreAllMocks(); runtime.dispose();}
});
