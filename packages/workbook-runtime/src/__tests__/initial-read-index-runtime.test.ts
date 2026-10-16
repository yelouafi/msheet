import {dependencyTraceSegments} from "../internal/dependency-trace";
import {expect, it, vi} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {readStoredCell, storedCellCoordinatesInRange} from "../internal/cell-store";
import {InitialReadIndexBuilder, readIndexPages} from "../internal/read-index";
import {NumericDependencyProjection} from "../internal/numeric-dependency-projection";
import * as dependencyTrace from "../internal/dependency-trace";
import {planDocumentFormulaCalculation} from "../prepare-document-formula-calculation";
import {createFormulaEnvironment} from "../formula-environment";
import {createCommandBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";

const sheetId = "sheet-1", options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
const onError = (error: unknown) => {throw error;};

it("builds initial indexes without replaying packed dependency effects and keeps later trace deltas active", async () => {
  const source = new WorkbookRuntime(options, onError);
  try {
    expect((await source.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "1"}, {row: 0, col: 1, input: "=A1+1"}, {row: 0, col: 2, input: "3"},
    ]})).status).toBe("committed");
    const document = source.snapshot().document(), finish = NumericDependencyProjection.prototype.planFinishCells;
    let finished = 0;
    vi.spyOn(dependencyTrace, "readDependencies").mockImplementation(() => {throw Error("Packed dependency effects were expanded.");});
    vi.spyOn(NumericDependencyProjection.prototype, "planFinishCells").mockImplementation(function (this: NumericDependencyProjection) {
      const plan = finish.call(this);
      return (function* () {
        const result = yield* plan; finished++;
        return result;
      })();
    });
    const loaded = loadWorkbookRuntime(document, {...options, resultAgreement: "strict"}, onError);
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(finished).toBeGreaterThan(0); expect(loaded.runtime.snapshot().document()).toEqual(document);
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=A1+C1"}]})).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 4});
      expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "5"}]})).status).toBe("committed");
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 6});
    } finally {loaded.runtime.dispose();}
  } finally {source.dispose(); vi.restoreAllMocks();}
});

it("registers actual volatile calls during initial capture and preserves replayed stamps and later recalculation", async () => {
  vi.useFakeTimers({toFake: ["Date"]}); vi.setSystemTime(new Date("2024-01-02T12:00:00Z"));
  const source = new WorkbookRuntime(options, onError);
  try {
    expect((await source.execute({kind: "cells.write", sheetId, writes: ["=TODAY()", "=A1+1", "=1+1", "=RAND()", "=IF(FALSE,RAND(),1)"].map((input, col) => ({row: 0, col, input}))})).status).toBe("committed");
    const document = source.snapshot().document();
    vi.setSystemTime(new Date("2024-01-05T12:00:00Z"));
    const loaded = WorkbookRuntime.fromDocument(document, {...options, resultAgreement: "strict"}, onError);
    if (loaded.status !== "loaded") throw Error(loaded.message);
    const runtime = loaded.runtime;
    const volatile = () => [...storedCellCoordinatesInRange(runtime.read().state.calculation.volatileFormulas[sheetId], 0, 0, 10, 10)];
    try {
      expect(loaded.report).toMatchObject({changedCells: 0, resourceErrors: 0});
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 45293});
      expect(volatile()).toEqual([[0, 0], [0, 3]]);
      const edit = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 5, input: "1"}]});
      if (edit.status !== "committed") throw Error("Volatile edit failed");
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 45296});
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 45297});
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.value).toEqual({kind: "number", value: 2});
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.value).toEqual({kind: "number", value: 1}); expect(volatile()).toEqual([[0, 0], [0, 3]]);
      expect((await runtime.restore(edit.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(document);
      expect((await runtime.restore(edit.commit.history, "redo")).status).toBe("committed");
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 45296});
    } finally {runtime.dispose();}
  } finally {source.dispose(); vi.useRealTimers();}
});

it.each(["=UnknownName", "=PI()"])("keeps existing metadata-only dependencies on the ordinary path for %s", async input => {
  const runtime = new WorkbookRuntime(options, onError);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input}]})).status).toBe("committed");
    const previous = runtime.read().state, document = runtime.snapshot().document();
    expect(Object.keys(previous.calculation.readIndex)).toEqual([]);
    const trace = readStoredCell(previous.calculation.dependencies[sheetId], 0, 0);
    if (!trace.present) throw Error("Missing existing dependency trace");
    expect(trace.value.names.length + trace.value.functions.length).toBe(1);
    const edit = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=2"}]});
    if (edit.status !== "committed") throw Error("Metadata replacement failed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 2});
    expect(runtime.read().state.calculation.readIndex).toBe(previous.calculation.readIndex);
    expect((await runtime.restore(edit.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(document);
    expect((await runtime.restore(edit.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 2});
  } finally {runtime.dispose();}
});

it("preserves branch, range, input and spill invalidation after strict load, edits and history", async () => {
  const source = new WorkbookRuntime(options, onError);
  try {
    expect((await source.execute({kind: "cells.write", sheetId, writes: [
      ...["1", "3", "7", "=IF(A1,B1,C1)", "=D1+1", "=SUM(B1:C1)", "=FORMULATEXT(D1)"].map((input, col) => ({row: 0, col, input})),
      {row: 2, col: 0, input: "={10,20}"}, {row: 2, col: 2, input: "=SUM(A3:B3)"},
    ]})).status).toBe("committed");
    const original = source.snapshot().document(), loaded = loadWorkbookRuntime(original, {...options, resultAgreement: "strict"}, onError);
    if (loaded.status !== "loaded") throw Error(loaded.message);
    const runtime = loaded.runtime, retained = runtime.snapshot();
    const value = (row: number, col: number) => runtime.snapshot().cell(sheetId, {row, col})?.value;
    const write = async (row: number, col: number, input: string) => {
      const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
      if (result.status !== "committed") throw Error("Expected committed edit");
      return result.commit.history;
    };
    try {
      expect(retained.document()).toEqual(original);
      expect(value(0, 4)).toEqual({kind: "number", value: 4}); expect(value(2, 2)).toEqual({kind: "number", value: 30});
      await write(0, 1, "11");
      expect(value(0, 4)).toEqual({kind: "number", value: 12}); expect(value(0, 5)).toEqual({kind: "number", value: 18});
      await write(0, 0, "0"); await write(0, 1, "100");
      expect(value(0, 4)).toEqual({kind: "number", value: 8}); expect(value(0, 5)).toEqual({kind: "number", value: 107});
      await write(0, 2, "13");
      expect(value(0, 4)).toEqual({kind: "number", value: 14}); expect(value(0, 5)).toEqual({kind: "number", value: 113});
      await write(0, 3, "=B1+C1");
      expect(value(0, 4)).toEqual({kind: "number", value: 114}); expect(value(0, 6)).toBe("=B1+C1");
      const beforeSpill = runtime.snapshot().document(), blocked = await write(2, 1, "blocked");
      expect(value(2, 0)).toEqual({kind: "error", type: "#SPILL!"}); expect(value(2, 2)).toEqual({kind: "error", type: "#SPILL!"});
      expect((await runtime.restore(blocked, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(beforeSpill);
      expect((await runtime.restore(blocked, "redo")).status).toBe("committed"); expect(value(2, 0)).toEqual({kind: "error", type: "#SPILL!"});
      expect(retained.document()).toEqual(original);
      const saved = runtime.snapshot().document(), reloaded = loadWorkbookRuntime(saved, {...options, resultAgreement: "strict"}, onError);
      if (reloaded.status !== "loaded") throw Error(reloaded.message);
      try {expect(reloaded.runtime.snapshot().document()).toEqual(saved);} finally {reloaded.runtime.dispose();}
    } finally {runtime.dispose();}
  } finally {source.dispose();}
});

it.each(["return", "throw"])("discards a partially collected initial index when calculation plans %s", async method => {
  const runtime = new WorkbookRuntime({rows: 300, cols: 2}, onError);
  let plan: ReturnType<typeof planDocumentFormulaCalculation> | undefined;
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: 300}, (_, row) => [
      {row, col: 0, input: String(row)}, {row, col: 1, input: `=A${row + 1}+1`},
    ]).flat()})).status).toBe("committed");
    const state = runtime.read().state, addTrace = InitialReadIndexBuilder.prototype.addTrace;
    let updates = 0;
    vi.spyOn(InitialReadIndexBuilder.prototype, "addTrace").mockImplementation(function (this: InitialReadIndexBuilder, ...args) {
      updates++; return addTrace.apply(this, args);
    });
    const discard = vi.spyOn(InitialReadIndexBuilder.prototype, "discard");
    const discardProjection = vi.spyOn(NumericDependencyProjection.prototype, "discard");
    plan = planDocumentFormulaCalculation(state, createFormulaEnvironment([]), DEFAULT_CALCULATION_LIMITS,
      createCommandBudget(DEFAULT_CALCULATION_LIMITS), state.calculation.formulaEvaluations);
    let step = plan.next(); while (!step.done && updates === 0) step = plan.next();
    expect(step.done).toBe(false); expect(updates).toBeGreaterThan(0); expect(updates).toBeLessThan(300);
    expect(discard).not.toHaveBeenCalled();
    if (method === "return") plan.return(undefined as never);
    else expect(() => plan!.throw(Error("cancel index collection"))).toThrow("cancel index collection");
    expect(discard).toHaveBeenCalledTimes(1); expect(discardProjection).toHaveBeenCalledTimes(1); expect(runtime.read().state).toBe(state); expect(plan.next().done).toBe(true);
  } finally {plan?.return(undefined as never); vi.restoreAllMocks(); runtime.dispose();}
});

it("reuses an unchanged actual trace and index root, preserves held reads and restores exact history after range changes", async () => {
  const runtime = new WorkbookRuntime(options, onError);
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: ["1", "3", "3", "=IF(A1,B1,C1)", "=FORMULATEXT(D1)"].map((input, col) => ({row: 0, col, input}))})).status).toBe("committed");
    const state = runtime.read().state, held = readStoredCell(state.calculation.dependencies[sheetId], 0, 3);
    if (!held.present) throw Error("Missing trace");
    expect(held.value.values.map(range => range.left)).toEqual([0, 1]);
    const same = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "2"}]});
    if (same.status !== "committed") throw Error("Same-branch edit failed");
    const retained = runtime.read().state;
    expect(retained.calculation.dependencies[sheetId]).toBe(state.calculation.dependencies[sheetId]);
    expect(retained.calculation.readIndex).toBe(state.calculation.readIndex);
    const read = readStoredCell(retained.calculation.dependencies[sheetId], 0, 3); if (!read.present) throw Error("Missing retained trace");
    expect(read.value).toBe(held.value);
    const changed = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "0"}]});
    if (changed.status !== "committed") throw Error("Branch switch failed");
    const switched = runtime.read().state, trace = readStoredCell(switched.calculation.dependencies[sheetId], 0, 3);
    if (!trace.present) throw Error("Missing changed trace");
    expect(trace.value.values.map(range => range.left)).toEqual([0, 2]);
    expect(switched.calculation.readIndex).not.toBe(retained.calculation.readIndex);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 3});
    expect(held.value.values.map(range => range.left)).toEqual([0, 1]);
    expect((await runtime.restore(changed.commit.history, "undo")).status).toBe("committed");
    expect(runtime.read().state.calculation.dependencies[sheetId]).toBe(retained.calculation.dependencies[sheetId]);
    expect(runtime.read().state.calculation.readIndex).toBe(retained.calculation.readIndex);
    expect((await runtime.restore(changed.commit.history, "redo")).status).toBe("committed");
    expect(runtime.read().state.calculation.readIndex).toBe(switched.calculation.readIndex);
    const document = runtime.snapshot().document();
    expect(JSON.stringify(document)).not.toContain("trace-segment"); expect(JSON.stringify(document)).not.toContain("read-index-page");
    const reopened = loadWorkbookRuntime(document, {...options, resultAgreement: "strict"}, onError);
    if (reopened.status !== "loaded") throw Error(reopened.message);
    try {expect(reopened.runtime.snapshot().document()).toEqual(document);} finally {reopened.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("packs ordinary multi-command formula batches into bounded fresh live segments and preserves retained versions", async () => {
  const runtime = new WorkbookRuntime({rows: 600, cols: 3}, onError);
  const census = () => {
    const state = runtime.read().state, segments = new Map<object, number>();
    for (let row = 0; row < 600; row++) {
      const trace = readStoredCell(state.calculation.dependencies[sheetId], row, 1); if (!trace.present) continue;
      for (const {segment, count} of dependencyTraceSegments(trace.value)) segments.set(segment, count);
    }
    return {state, segments};
  };
  try {
    for (const start of [0, 300]) {
      expect((await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: 300}, (_, index) => {
        const row = start + index; return [{row, col: 0, input: "1"}, {row, col: 1, input: `=A${row + 1}+1`}];
      }).flat()})).status).toBe("committed");
    }
    const old = census(), retained = runtime.snapshot();
    expect(old.segments.size).toBe(4); expect([...old.segments.values()].sort((a,b) => a-b)).toEqual([44, 44, 256, 256]);
    const first = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=C1+1"}]});
    if (first.status !== "committed") throw Error("Single owner edit failed");
    const edited = readStoredCell(runtime.read().state.calculation.dependencies[sheetId], 0, 1); if (!edited.present) throw Error("Missing edited trace");
    expect(dependencyTraceSegments(edited.value)).toHaveLength(1); expect(dependencyTraceSegments(edited.value)[0].count).toBe(1);
    expect(old.segments.has(dependencyTraceSegments(edited.value)[0].segment)).toBe(false);
    const changed = await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: 600}, (_, row) => ({row, col: 1, input: `=C${row + 1}+2`}))});
    if (changed.status !== "committed") throw Error("Live batch edit failed");
    const next = census();
    // Owner zero already reads C1 and reuses its one-slot segment. The other
    // 599 changed owners share three fresh segments within this command.
    expect(next.segments.size).toBe(4); expect([...next.segments.values()].sort((a,b) => a-b)).toEqual([1, 87, 256, 256]);
    expect(retained.cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 2});
    expect(runtime.snapshot().cell(sheetId, {row: 599, col: 1})?.value).toEqual({kind: "number", value: 2});
    const indexed = new Set([...readIndexPages(next.state.calculation.readIndex.SHEET1)].flatMap(page => page.segmentTokens));
    expect(indexed.size).toBe(next.segments.size); for (const segment of indexed) expect(next.segments.has(segment)).toBe(true);
    expect((await runtime.restore(changed.commit.history, "undo")).status).toBe("committed");
    expect((await runtime.restore(changed.commit.history, "redo")).status).toBe("committed");
    expect(runtime.read().state.calculation.readIndex).toBe(next.state.calculation.readIndex);
  } finally {runtime.dispose();}
});
