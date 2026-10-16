import {WorkbookRuntime} from "../WorkbookRuntime";
import {planWorkbookCommand} from "../prepare-command";
import {createFormulaEnvironment} from "../formula-environment";
import {CalculationReads} from "../features/calculation-reads";
import {expect, it, vi} from "vitest";
import {ownData} from "../internal/owned-data";
import {captureDependencies, dependencyTraceSegments, traceLocators, locatorEntry} from "../internal/dependency-trace";
import {ReadIndexEditor, InitialReadIndexBuilder, updateReadIndex, intersectingReads, readIndexPages} from "../internal/read-index";
import {InitialDependencyProjection} from "../features/initial-dependency-projection";
import {NumericDependencyProjection} from "../internal/numeric-dependency-projection";
import {captureNumericDependencyBatch} from "../internal/dependency-trace";
async function gc() {
  const v8 = "node:v8", vm = "node:vm", timers = "node:timers/promises";
  const {setFlagsFromString} = await import(v8), {runInNewContext} = await import(vm), {setImmediate} = await import(timers);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  for (let pass = 0; pass < 5; pass++) {await setImmediate(); collect();}
}
function longTrace() {
  const ranges = Array.from({length: 1025}, (_, row) => ({sheet: "S", top: row, bottom: row, left: 0, right: 0}));
  const reads = ownData({values: ranges, inputs: [], occupancy: [], tables: [], names: [], visibility: [], functions: []});
  const token = captureDependencies(reads, {sheetId: "owner", row: 1, col: 2});
  return {locator: traceLocators(token).next().value!, refs: dependencyTraceSegments(reads).map(value => new WeakRef(value.segment)), trace: new WeakRef(token), source: new WeakRef(reads)};
}
it("a retained locator pins only its segment, without its long owner trace, source record or other segments", async () => {
  const held = longTrace(); await gc();
  expect(locatorEntry(held.locator).owner).toEqual({sheetId: "owner", row: 1, col: 2});
  expect(held.refs).toHaveLength(5); expect(held.refs[0].deref()).toBe(held.locator.segment);
  for (const reference of held.refs.slice(1)) expect(reference.deref()).toBeUndefined();
  expect(held.trace.deref()).toBeUndefined(); expect(held.source.deref()).toBeUndefined();
});
function populate(editor: ReadIndexEditor) {
  const refs: WeakRef<object>[] = [];
  for (let row = 0; row < 600; row++) {
    const reads = ownData({values: [{sheet: "S", top: row, bottom: row, left: 0, right: 0}], inputs: [], occupancy: [], names: [], visibility: [], tables: [], functions: []});
    editor.update({sheetId: "owner", row, col: 0}, undefined, reads);
    refs.push(...dependencyTraceSegments(reads).map(value => new WeakRef(value.segment)));
  }
  return refs;
}
it.each(["discard", "unstarted return", "unstarted throw", "sealing return", "sealing throw", "finish"])("releases edited segments after %s while retaining the abandoned editor and generator", async phase => {
  const editor = new ReadIndexEditor({}), refs = populate(editor), plan = phase === "discard" ? undefined : editor.planFinish();
  if (phase.startsWith("sealing")) expect(plan!.next().done).toBe(false);
  if (phase === "discard") editor.discard();
  else if (phase.endsWith("return")) plan!.return({});
  else if (phase.endsWith("throw")) expect(() => plan!.throw(Error("cancel"))).toThrow("cancel");
  else while (!plan!.next().done) { /* Drop completed projection. */ }
  await gc(); expect(refs).toHaveLength(600);
  for (const reference of refs) expect(reference.deref()).toBeUndefined();
  expect(plan?.next().done ?? true).toBe(true);
  expect(() => editor.update({sheetId: "owner", row: 0, col: 0}, undefined, undefined)).toThrow("closed");
});
function pending(projection: InitialDependencyProjection) {
  const refs: WeakRef<object>[] = [];
  for (let row = 0; row < 600; row++) {
    const source = ownData({values: [{sheet: "S", top: row, bottom: row, left: 0, right: 0}], inputs: [], occupancy: [], tables: [], names: [], visibility: [], functions: []});
    refs.push(new WeakRef(source.values)); projection.set(row, 0, source);
  }
  return refs;
}
it.each(["discard", "unstarted", "sealing"])("releases initial trace drafts and source graphs after %s", async phase => {
  const projection = new InitialDependencyProjection("owner"), refs = pending(projection);
  const plan = phase === "discard" ? undefined : projection.planFinishProjection();
  if (phase === "sealing") expect(plan!.next().done).toBe(false);
  if (phase === "discard") projection.discard(); else plan!.return(undefined as never);
  await gc(); expect(refs).toHaveLength(600);
  for (const reference of refs) expect(reference.deref()).toBeUndefined();
  expect(plan?.next().done ?? true).toBe(true);
  expect(() => projection.set(900, 0, ownData({values: [], inputs: [], occupancy: [], tables: [], functions: [], visibility: [], names: []}))).toThrow("closed");
});

function abandonedBase(initial: boolean) {
  const reads = ownData({values: [{sheet: "S", top: 1, bottom: 1, left: 0, right: 0}], inputs: [], occupancy: [], names: [], visibility: [], tables: [], functions: []});
  const base = updateReadIndex({}, {sheetId: "owner", row: 0, col: 0}, undefined, reads);
  const ref = new WeakRef(base.S!);
  const editor = initial ? new InitialReadIndexBuilder(base) : new ReadIndexEditor(base);
  const plan = editor.planFinish(); plan.return({});
  return {editor, plan, ref};
}
it.each([false, true])("canceled finalization releases the old index root with initial=%s", async initial => {
  const held = abandonedBase(initial); await gc();
  expect(held.ref.deref()).toBeUndefined(); expect(held.plan.next().done).toBe(true);
  expect(() => held.editor.update({sheetId: "owner", row: 0, col: 0}, undefined, undefined)).toThrow("closed");
});

function retargeted() {
  const owner = {sheetId: "owner", row: 0, col: 0};
  const values = Array.from({length: 257}, (_, row) => ({sheet: "S", top: row, bottom: row, left: 0, right: 0}));
  const before = ownData({values, inputs: [], occupancy: [], functions: [], names: [], tables: [], visibility: []});
  captureDependencies(before, owner);
  const refs = dependencyTraceSegments(before).map(value => new WeakRef(value.segment));
  const base = updateReadIndex({}, owner, undefined, before);
  const after = ownData({...before, values: [...before.values.slice(0, 256), {sheet: "S", top: 1000, bottom: 1000, left: 0, right: 0}]});
  captureDependencies(after, owner, before);
  const index = updateReadIndex(base, owner, before, after);
  return {index, after, refs};
}
it("retargets common keys and branch fences to the changed owner's exact forward segments", async () => {
  const held = retargeted(), expected = new Set(dependencyTraceSegments(held.after).map(value => value.segment));
  const indexed = new Set([...readIndexPages(held.index.S)].flatMap(page => page.segmentTokens));
  expect(indexed.size).toBe(expected.size);
  for (const segment of indexed) expect(expected.has(segment)).toBe(true);
  expect([...readIndexPages(held.index.S)].filter(page => !page.leaf)).toHaveLength(1);
  expect([...intersectingReads(held.index.S, {sheet: "S", top: 0, bottom: 1000, left: 0, right: 0})]).toHaveLength(257);
  await gc(); expect(held.refs).toHaveLength(2);
  for (const reference of held.refs) expect(reference.deref()).toBeUndefined();
});
function initialSegments(builder: InitialReadIndexBuilder) {
  const refs: WeakRef<object>[] = [];
  for (let row = 0; row < 300; row++) {
    const reads = ownData({values: [{sheet: "S", top: 300 - row, bottom: 400, left: row % 9, right: 20}], inputs: [], occupancy: [], functions: [], names: [], tables: [], visibility: []});
    builder.update({sheetId: "owner", row, col: 0}, undefined, reads);
    refs.push(...dependencyTraceSegments(reads).map(value => new WeakRef(value.segment)));
  }
  return refs;
}
function initialPauses() {const builder = new InitialReadIndexBuilder({}); initialSegments(builder); const plan = builder.planFinish(); let pauses = 0; while (!plan.next().done) pauses++; return pauses;}
it.each([
  {phase: "collection", method: "discard"}, {phase: "before", method: "return"}, {phase: "before", method: "throw"},
  {phase: "sort", method: "discard"}, {phase: "seal", method: "return"}, {phase: "seal", method: "throw"}, {phase: "finish", method: "finish"},
])("releases initial locator segments after $method at $phase with builder and generator retained", async ({phase, method}) => {
  const pauses = initialPauses(); expect(pauses).toBeGreaterThan(20);
  const builder = new InitialReadIndexBuilder({}), refs = initialSegments(builder), plan = phase === "collection" ? undefined : builder.planFinish();
  if (phase === "sort" || phase === "seal") for (let step = 0; step < (phase === "seal" ? pauses - 1 : 1); step++) expect(plan!.next().done).toBe(false);
  if (method === "discard") builder.discard(); else if (method === "return") plan!.return({});
  else if (method === "throw") expect(() => plan!.throw(Error("cancel initial locators"))).toThrow("cancel initial locators");
  else while (!plan!.next().done) { /* Drop completed index. */ }
  await gc(); expect(refs).toHaveLength(300);
  for (const reference of refs) expect(reference.deref()).toBeUndefined();
  expect(plan?.next().done ?? true).toBe(true);
  expect(() => builder.update({sheetId: "owner", row: 0, col: 0}, undefined, undefined)).toThrow("closed");
});

it.each(["pending", "sealed"])("canceled live metadata releases %s batch records while its generator remains retained", async phase => {
  const runtime = new WorkbookRuntime({rows: 600, cols: 3}, error => {throw error;});
  let plan: ReturnType<typeof planWorkbookCommand> | undefined;
  const refs: WeakRef<object>[] = [];
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 600}, (_, row) => ({row, col: 1, input: `=A${row + 1}+1`}))})).status).toBe("committed");
    const before = runtime.read(), numericRanges = CalculationReads.prototype.numericRanges,
      setTrace = NumericDependencyProjection.prototype.setTrace, seen = new WeakSet<object>();
    const spy = phase === "pending"
      ? vi.spyOn(CalculationReads.prototype, "numericRanges").mockImplementation(function (this: CalculationReads, kind) {
        if (!seen.has(this)) {seen.add(this); refs.push(new WeakRef(this));}
        return numericRanges.call(this, kind);
      })
      : vi.spyOn(NumericDependencyProjection.prototype, "setTrace").mockImplementation(function (this: NumericDependencyProjection, row, col, token) {
        refs.push(new WeakRef(token)); return setTrace.call(this, row, col, token);
      });
    plan = planWorkbookCommand(before, ownData({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 600}, (_, row) => ({row, col: 1, input: `=C${row + 1}+1`}))}), createFormulaEnvironment([]));
    let step = plan.next(); while (!step.done && refs.length < (phase === "pending" ? 1 : 256)) step = plan.next();
    expect(step.done).toBe(false); expect(refs.length).toBeGreaterThan(0); expect(refs.length).toBeLessThan(600);
    if (phase === "pending") expect(refs.length).toBeLessThan(256); else expect(refs.length).toBeGreaterThanOrEqual(256);
    plan.return(undefined as never); spy.mockClear(); spy.mockRestore();
    await gc(); for (const reference of refs) expect(reference.deref()).toBeUndefined();
    expect(runtime.read()).toBe(before); expect(plan.next().done).toBe(true);
  } finally {plan?.return(undefined as never); vi.restoreAllMocks(); runtime.dispose();}
});

function numericDrafts() {
  const projection = new NumericDependencyProjection(null), refs: WeakRef<object>[] = [];
  for (let row = 0; row < 300; row++) {
    const reads = new CalculationReads(); reads.rangeFields("values", "S", row, 0, row, 0);
    const [token] = captureNumericDependencyBatch([{reads, owner: {sheetId: "owner", row, col: 0}}]);
    projection.setTrace(row, 0, token); refs.push(new WeakRef(token));
  }
  return {projection, refs};
}
it.each(["discard", "unstarted return", "unstarted throw", "sealing return", "sealing throw", "finish"])("releases numeric projection traces after %s with its editor and plan retained", async phase => {
  const held = numericDrafts(), plan = phase === "discard" ? undefined : held.projection.planFinishCells();
  if (phase.startsWith("sealing")) expect(plan!.next().done).toBe(false);
  if (phase === "discard") held.projection.discard();
  else if (phase.endsWith("return")) plan!.return(null);
  else if (phase.endsWith("throw")) expect(() => plan!.throw(Error("cancel numeric projection"))).toThrow("cancel numeric projection");
  else while (!plan!.next().done) { /* Drop published trace projection. */ }
  await gc(); expect(held.refs).toHaveLength(300);
  for (const reference of held.refs) expect(reference.deref()).toBeUndefined();
  expect(plan?.next().done ?? true).toBe(true);
  expect(() => held.projection.delete(0, 0)).toThrow("closed");
});
