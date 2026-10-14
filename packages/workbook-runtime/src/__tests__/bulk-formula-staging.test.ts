import {expect, it, vi} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {InitialCalculatedProjection} from "../internal/initial-calculated-projection";
import {StoredProgramCodec} from "../internal/stored-formula-program";
import {PackedGraphCodec} from "../internal/packed-graph";
import {InitialReadIndexBuilder} from "../internal/read-index";
import {planCalculatedState} from "../prepare-calculated-state";
import {createFormulaEnvironment} from "../formula-environment";
import {createCommandBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import {exportWorkbookDocument} from "../export-workbook-document";
import {ownData} from "../internal/owned-data";
import {unobservedStoredCells} from "../internal/cell-store";

async function collection() {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  return async () => {for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}};
}

it.each([
  {kind: "programs", started: false, method: "return"}, {kind: "programs", started: true, method: "return"},
  {kind: "programs", started: false, method: "throw"}, {kind: "programs", started: true, method: "throw"},
  {kind: "results", started: false, method: "return"}, {kind: "results", started: true, method: "return"},
  {kind: "results", started: false, method: "throw"}, {kind: "results", started: true, method: "throw"},
])("releases canceled $kind capture staging with started=$started via $method while retaining the owner and plan", async ({kind, started, method}) => {
  const collect = await collection(), references: WeakRef<object>[] = [];
  const original = PackedGraphCodec.prototype.capture;
  const spy = vi.spyOn(PackedGraphCodec.prototype, "capture").mockImplementation(function (this: PackedGraphCodec<unknown>, value) {
    const captured = original.call(this, value); references.push(new WeakRef(captured)); return captured;
  });
  const codec = new StoredProgramCodec(), owner = kind === "programs" ? codec.createInitialBuilder() : new InitialCalculatedProjection(null);
  let plan: Generator<void, unknown>;
  try {
    if (owner instanceof InitialCalculatedProjection) {
      for (let row = 0; row < 300; row++) owner.set(row, 0, {value: {kind: "number", value: row}});
      plan = owner.planFinishCells();
    } else {
      for (let row = 0; row < 300; row++) owner.set(row, 0, {kind: "invalid", message: `invalid ${row}`});
      plan = owner.planFinish();
    }
    expect(references).toHaveLength(300); spy.mockClear();
    if (started) expect(plan.next().done).toBe(false);
    if (method === "return") plan.return(undefined); else expect(() => plan.throw(Error("cancel staging"))).toThrow("cancel staging");
    await collect();
    for (const reference of references) expect(reference.deref()).toBeUndefined();
    expect(plan.next().done).toBe(true);
  } finally {owner.discard(); codec.close(); spy.mockRestore();}
});

it("releases every completed or obsolete spill-restart result projection before the read index is built", async () => {
  const collect = await collection(), runtime = new WorkbookRuntime({rows: 300, cols: 8}, error => {throw error;});
  let plan: ReturnType<typeof planCalculatedState> | undefined;
  const projections: WeakRef<object>[] = [], seen = new WeakSet<object>();
  try {
    const writes = Array.from({length: 300}, (_, row) => [{row, col: 0, input: String(row)}, {row, col: 1, input: `=A${row + 1}+1`}]).flat();
    writes.push({row: 0, col: 4, input: "={10,20}"}, {row: 0, col: 5, input: "blocked"});
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
    const captured = runtime.read().state, expected = runtime.snapshot().document();
    expect(expected.results.cells["sheet-1"]).toHaveLength(602);
    const originalSet = InitialCalculatedProjection.prototype.set, originalIndex = InitialReadIndexBuilder.prototype.planFinish;
    const set = vi.spyOn(InitialCalculatedProjection.prototype, "set").mockImplementation(function (this: InitialCalculatedProjection, row, col, value) {
      if (!seen.has(this)) {seen.add(this); projections.push(new WeakRef(this));}
      originalSet.call(this, row, col, value);
    });
    let indexStarted = false;
    const index = vi.spyOn(InitialReadIndexBuilder.prototype, "planFinish").mockImplementation(function (this: InitialReadIndexBuilder) {
      indexStarted = true; return originalIndex.call(this);
    });
    // A first-formula command has no previous programs but permits a scoped
    // spill restart (full document reconstruction instead settles in passes).
    const candidate = ownData({...captured, calculation: {...captured.calculation, cells: {}, programs: {}, dependencies: {},
      readIndex: {}, volatileFormulas: {}, spillAnchors: {}, formulaEvaluations: {}}});
    const changes = {"sheet-1": {*[Symbol.iterator]() {
      for (const [row, col, value] of unobservedStoredCells(captured.document.sheets["sheet-1"].cells))
        yield {row, col, before: {present: false as const}, after: {present: true as const, value}};
    }}};
    plan = planCalculatedState(candidate, changes, createFormulaEnvironment([]), DEFAULT_CALCULATION_LIMITS,
      new Date(captured.evaluation.time), createCommandBudget(DEFAULT_CALCULATION_LIMITS), true,
      {replayEvaluations: captured.calculation.formulaEvaluations});
    let step = plan.next(); while (!step.done && !indexStarted) step = plan.next();
    expect(indexStarted).toBe(true); expect(step.done).toBe(false); expect(projections.length).toBeGreaterThan(1);
    set.mockClear(); index.mockClear();
    await collect();
    for (const projection of projections) expect(projection.deref()).toBeUndefined();
    while (!step.done) step = plan.next();
    if (step.value.status !== "prepared") throw Error(`Unexpected ${step.value.status}`);
    expect(exportWorkbookDocument(step.value.state, createCommandBudget(DEFAULT_CALCULATION_LIMITS))).toEqual(expected);
    expect(runtime.read().state).toBe(captured);
  } finally {plan?.return(undefined as never); vi.restoreAllMocks(); runtime.dispose();}
});
