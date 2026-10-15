import {expect, it, vi} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {planDocumentFormulaCalculation} from "../prepare-document-formula-calculation";
import {createFormulaEnvironment} from "../formula-environment";
import {createCommandBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import {CellEditor} from "../internal/cell-store";
import {InitialReadIndexBuilder} from "../internal/read-index";
import {exportWorkbookDocument} from "../export-workbook-document";
import {CalculationReads} from "../features/calculation-reads";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {DependencyCellCodec} from "../internal/dependency-cell-codec";
import {InitialCalculatedProjection} from "../internal/initial-calculated-projection";
import {InitialProgramBuilder} from "../internal/stored-formula-program";

it("releases consumed calculation and dependency editors while the read index is still suspended", async () => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const runtime = new WorkbookRuntime({rows: 300, cols: 2}, error => {throw error;});
  let plan: ReturnType<typeof planDocumentFormulaCalculation> | undefined;
  const calculated: WeakRef<object>[] = [], dependencies: WeakRef<object>[] = [];
  const compiled: WeakRef<object>[] = [];
  const readTraces: WeakRef<CalculationReads>[] = [];
  let indexStarted = false;
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes:
      Array.from({length: 300}, (_, row) => [{row, col: 0, input: String(row)}, {row, col: 1, input: `=A${row + 1}+1`}]).flat(),
    })).status).toBe("committed");
    const captured = runtime.read().state, expected = runtime.snapshot().document();
    const finishCells = InitialCalculatedProjection.prototype.planFinishCells, finishProjection = CellEditor.prototype.planFinishProjection,
      finishIndex = InitialReadIndexBuilder.prototype.planFinish, finishReads = CalculationReads.prototype.finish,
      finishBuilder = CellStoreBuilder.prototype.planFinish, finishPrograms = InitialProgramBuilder.prototype.planFinish;
    const builderSpy = vi.spyOn(CellStoreBuilder.prototype, "planFinish").mockImplementation(function (this: CellStoreBuilder<unknown>) {
      if (this.codec instanceof DependencyCellCodec && this.has(0, 1)) dependencies.push(new WeakRef(this));
      return finishBuilder.call(this);
    });
    const readsSpy = vi.spyOn(CalculationReads.prototype, "finish").mockImplementation(function (this: CalculationReads, previous) {
      readTraces.push(new WeakRef(this)); return finishReads.call(this, previous);
    });
    const programsSpy = vi.spyOn(InitialProgramBuilder.prototype, "planFinish").mockImplementation(function (this: InitialProgramBuilder) {
      compiled.push(new WeakRef(this)); return finishPrograms.call(this);
    });
    const cellsSpy = vi.spyOn(InitialCalculatedProjection.prototype, "planFinishCells").mockImplementation(function (this: InitialCalculatedProjection) {
      calculated.push(new WeakRef(this));
      return finishCells.call(this);
    });
    const projectionSpy = vi.spyOn(CellEditor.prototype, "planFinishProjection").mockImplementation(function (this: CellEditor<unknown>) {
      dependencies.push(new WeakRef(this)); return finishProjection.call(this);
    });
    const indexSpy = vi.spyOn(InitialReadIndexBuilder.prototype, "planFinish").mockImplementation(function (this: InitialReadIndexBuilder) {
      indexStarted = true; return finishIndex.call(this);
    });
    plan = planDocumentFormulaCalculation(captured, createFormulaEnvironment([]), DEFAULT_CALCULATION_LIMITS,
      createCommandBudget(DEFAULT_CALCULATION_LIMITS), captured.calculation.formulaEvaluations);
    let step = plan.next(); while (!step.done && !indexStarted) step = plan.next();
    expect(indexStarted).toBe(true); expect(step.done).toBe(false);
    expect(calculated).toHaveLength(1); expect(dependencies).toHaveLength(1); expect(compiled).toHaveLength(1);
    // The observers must not retain their recorded method contexts/results.
    cellsSpy.mockClear(); programsSpy.mockClear(); projectionSpy.mockClear(); indexSpy.mockClear(); readsSpy.mockClear(); builderSpy.mockClear();
    for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
    expect(calculated[0].deref()).toBeUndefined(); expect(dependencies[0].deref()).toBeUndefined();
    expect(compiled[0].deref()).toBeUndefined();
    expect(readTraces).toHaveLength(300);
    for (const reference of readTraces) expect(reference.deref()).toBeUndefined();
    while (!step.done) step = plan.next();
    if (step.value.status !== "prepared") throw Error(`Unexpected ${step.value.status}`);
    expect(exportWorkbookDocument(step.value.state, createCommandBudget(DEFAULT_CALCULATION_LIMITS))).toEqual(expected);
    expect(runtime.read().state).toBe(captured);
  } finally {plan?.return(undefined as never); vi.restoreAllMocks(); runtime.dispose();}
});
