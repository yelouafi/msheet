import {afterEach, expect, it, vi} from "vitest";
import {CalculationReads} from "../features/calculation-reads";
import {NumericDependencyRanges} from "../internal/numeric-dependency-ranges";
import {NumericDependencyProjection} from "../internal/numeric-dependency-projection";
import {readDependencyTrace} from "../internal/dependency-cell-codec";
import * as trace from "../internal/dependency-trace";
import {InitialReadIndexBuilder, ReadIndexEditor, intersectingReads, readIndexPages} from "../internal/read-index";
import {readStoredCell} from "../internal/cell-store";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {strictReload} from "./helpers/strict-reload";

afterEach(() => vi.restoreAllMocks());
function finish<T>(plan: Generator<void, T>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}
const owner = {sheetId: "owner", row: 5, col: 7};
function collect(count: number) {
  const reads = new CalculationReads();
  for (let row = 0; row < count; row++) {
    reads.rangeFields("values", "missing", row, 2 ** 35, row + 2, Number.MAX_SAFE_INTEGER);
    reads.rangeFields("values", "MISSING", row, 2 ** 35, row + 2, Number.MAX_SAFE_INTEGER);
  }
  return reads;
}

it.each([0, 1, 8, 9, 255, 256, 257, 1025])("constructs %i ordered numeric reads with exact bounded shared channels", count => {
  const reads = collect(count), logical = reads.finish();
  const [token] = trace.captureNumericDependencyBatch([{reads, owner}]), decoded = trace.readDependencies(token);
  expect(decoded).toEqual(logical);
  expect(decoded.values).toHaveLength(count);
  const segments = trace.dependencyTraceSegments(decoded);
  expect(segments.map(value => value.count)).toEqual(Array.from({length: Math.ceil(count / 256)}, (_, i) => Math.min(256, count - i * 256)));
  expect(segments.reduce((total, value) => total + value.bytes, 0)).toBe(count * 55);
  const locators = [...trace.traceLocators(token)]; expect(locators).toHaveLength(count);
  for (const locator of locators) expect(trace.locatorEntry(locator).owner).toEqual(owner);
  expect(trace.captureNumericDependencyBatch([{reads: collect(count), owner, previous: token}])[0]).toBe(token);
});

it("keeps all seven channels, ordered deduplication, metadata-only sharing and separate channel observations", () => {
  const reads = collect(257);
  reads.rangeFields("inputs", "missing", 4, 1, 9, 7);
  reads.rangeFields("occupancy", "missing", 4, 1, 9, 7);
  reads.rangeFields("inputs", "missing", 4, 1, 9, 7);
  reads.visibility("Sheet", 2 ** 35, "hidden"); reads.visibility("sheet", 9, "filtered");
  reads.table(undefined, "table-sheet"); reads.table("Table1", "table-sheet");
  reads.name(" rate ", "Sheet", "owner"); reads.name("rate", undefined, "owner");
  reads.function("custom", true); reads.function("other", true); reads.function("custom", false);
  const [first] = trace.captureNumericDependencyBatch([{reads, owner}]);
  const logical = trace.readDependencies(first);
  expect(logical).toEqual(reads.finish());
  expect(logical.inputs).toHaveLength(1); expect(logical.occupancy).toHaveLength(1);
  expect(logical.inputs[0]).not.toBe(logical.occupancy[0]);
  expect(logical.functions).toEqual([{id: "custom", volatile: false}, {id: "other", volatile: true}]);
  const index = new InitialReadIndexBuilder({}); index.addTrace(first); const originalIndex = finish(index.planFinish());
  reads.function("other", false);
  const [second] = trace.captureNumericDependencyBatch([{reads, owner, previous: first}]);
  expect(second).not.toBe(first);
  expect(trace.sameDependencyRanges(first, second)).toBe(true);
  const editor = new ReadIndexEditor(originalIndex); editor.updateTrace(first, second);
  expect(finish(editor.planFinish())).toBe(originalIndex);
  expect(trace.readDependencies(second).functions).toEqual([{id: "custom", volatile: false}, {id: "other", volatile: false}]);
  expect(trace.readDependencies(first)).toBe(logical);
  const fresh = new CalculationReads(); fresh.rangeFields("values", "OTHER", 0, 0, 0, 0);
  const [changed] = trace.captureNumericDependencyBatch([{reads: fresh, owner, previous: first}]);
  expect(trace.readDependencies(changed).values).toEqual([{sheet: "OTHER", top: 0, left: 0, bottom: 0, right: 0}]);
  expect(trace.readDependencies(changed).visibility).toEqual([]);
});

it("copies collector inputs and detaches both sealed traces and logical snapshots from subsequent writes", () => {
  const ranges = new NumericDependencyRanges(); ranges.add("s", 1, 2, 3, 4);
  const logical = ranges.finish(); ranges.add("s", 5, 6, 7, 8);
  expect(logical).toEqual([{sheet: "S", top: 1, left: 2, bottom: 3, right: 4}]);
  expect(ranges.finish(logical)).toHaveLength(2);
  const reads = collect(1), [token] = trace.captureNumericDependencyBatch([{reads, owner}]);
  reads.rangeFields("values", "later", 1, 1, 1, 1);
  expect(trace.readDependencies(token).values).toHaveLength(1);
});

it("shares initial segments across 256 sheet identities and copies untouched block slots without decoding", () => {
  const entries = Array.from({length: 256}, (_, row) => {
    const reads = new CalculationReads(); reads.rangeFields("values", `target-${row}`, row, 1, row, 1);
    return {reads, owner: {sheetId: `owner-${row}`, row, col: 0}};
  });
  const tokens = trace.captureNumericDependencyBatch(entries), projection = new NumericDependencyProjection(null);
  for (let row = 0; row < 256; row++) projection.setTrace(row, 0, tokens[row]);
  const original = finish(projection.planFinishCells());
  const tail = trace.readDependencies(tokens[255]);
  expect(trace.dependencyTraceSegments(tail)[0]).toMatchObject({count: 256, dictionaries: 512});
  expect(tail.values).toEqual([{sheet: "TARGET-255", top: 255, left: 1, bottom: 255, right: 1}]);
  const decoder = vi.spyOn(trace, "readDependencies").mockImplementation(() => {throw Error("Unexpected logical dependency decode");});
  const reads = new CalculationReads(); reads.rangeFields("values", "new", 0, 2, 0, 2);
  const [changed] = trace.captureNumericDependencyBatch([{reads, owner: entries[10].owner, previous: tokens[10]}]);
  const editor = new NumericDependencyProjection(original); editor.setTrace(10, 0, changed);
  const next = finish(editor.planFinishCells());
  expect(readDependencyTrace(next, 10, 0)).toBe(changed);
  expect(readDependencyTrace(original, 10, 0)).toBe(tokens[10]);
  for (let row = 0; row < 256; row++) if (row !== 10) expect(readDependencyTrace(next, row, 0)).toBe(tokens[row]);
  const unchanged = new NumericDependencyProjection(next); unchanged.setTrace(10, 0, changed);
  expect(finish(unchanged.planFinishCells())).toBe(next);
  expect(decoder).not.toHaveBeenCalled();
});

it("retargets unchanged edges onto the new trace segment when another edge changes", () => {
  const before = new CalculationReads(); before.rangeFields("values", "s", 0, 0, 0, 0); before.rangeFields("values", "s", 1, 0, 1, 0);
  const [a] = trace.captureNumericDependencyBatch([{reads: before, owner}]);
  const initial = new InitialReadIndexBuilder({}); initial.addTrace(a); const index = finish(initial.planFinish());
  const after = new CalculationReads(); after.rangeFields("values", "s", 0, 0, 0, 0); after.rangeFields("values", "s", 2, 0, 2, 0);
  const [b] = trace.captureNumericDependencyBatch([{reads: after, owner, previous: a}]);
  const editor = new ReadIndexEditor(index); editor.updateTrace(a, b); const next = finish(editor.planFinish());
  const values = [...intersectingReads(next.S, {sheet: "S", top: 0, left: 0, bottom: 2, right: 0})];
  expect(values).toHaveLength(2); expect(values.map(read => read.top)).toEqual([0, 2]);
  const expected = trace.dependencyTraceSegments(trace.readDependencies(b))[0].segment;
  expect([...readIndexPages(next.S)].flatMap(page => page.segmentTokens)).toEqual([expected]);
  expect([...intersectingReads(index.S, {sheet: "S", top: 0, left: 0, bottom: 2, right: 0})].map(read => read.top)).toEqual([0, 1]);
});

it("initially builds, fully recalculates, switches equal-valued branches and deletes formulas without expanding dependency graphs", async () => {
  const runtime = new WorkbookRuntime({rows: 100, cols: 5, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;});
  const logicalFinish = vi.spyOn(CalculationReads.prototype, "finish").mockImplementation(() => {throw Error("Unexpected logical collector finish");});
  const decoder = vi.spyOn(trace, "readDependencies").mockImplementation(() => {throw Error("Unexpected dependency decode");});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "TRUE"}, {row: 0, col: 1, input: "5"}, {row: 0, col: 2, input: "5"},
      ...Array.from({length: 70}, (_, row) => ({row, col: 3, input: "=IF(A1,B1,C1)"})),
    ]})).status).toBe("committed");
    const original = runtime.read().state.calculation;
    expect((await runtime.execute({kind: "workbook.recalculate", mode: "all"})).status).toBe("committed");
    expect(runtime.read().state.calculation.dependencies["sheet-1"]).toBe(original.dependencies["sheet-1"]);
    expect(runtime.read().state.calculation.readIndex).toBe(original.readIndex);
    const before = runtime.snapshot().document();
    const switched = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "FALSE"}]});
    expect(switched.status).toBe("committed"); if (switched.status !== "committed") throw Error("Expected branch switch");
    expect(runtime.read().state.calculation.readIndex).not.toBe(original.readIndex);
    const after = runtime.snapshot().document();
    expect((await runtime.restore(switched.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(switched.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 3, input: "7"}, {row: 0, col: 2, input: "8"}]})).status).toBe("committed");
    expect(readDependencyTrace(runtime.read().state.calculation.dependencies["sheet-1"], 1, 3)).toBeUndefined();
    expect(logicalFinish).not.toHaveBeenCalled(); expect(decoder).not.toHaveBeenCalled();
    decoder.mockRestore(); logicalFinish.mockRestore();
    const current = readStoredCell(runtime.read().state.calculation.dependencies["sheet-1"], 0, 3);
    expect(current.present && current.value.values).toEqual([
      {sheet: "SHEET1", top: 0, left: 0, bottom: 0, right: 0}, {sheet: "SHEET1", top: 0, left: 2, bottom: 0, right: 2},
    ]);
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 3})?.value).toEqual({kind: "number", value: 8});
    expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 3})?.value).toEqual({kind: "number", value: 7});
    strictReload(runtime, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS});
  } finally {runtime.dispose();}
});
