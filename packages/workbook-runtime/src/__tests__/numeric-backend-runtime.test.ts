import {expect, it, vi} from "vitest";
import {numberBackend, type NumericBackend} from "@msheet/core/numeric";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
import {synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {captureWorkbookFormulaFunctionPacks, createWorkbookRuntime, loadWorkbookRuntime, importWorkbookRuntime, type WorkbookRuntime} from "../index";

const sheetId = "sheet-1", point = {row: 0, col: 0};
const range = (start: number, end = start, col = 0) => ({start: {row: start, col}, end: {row: end, col}});
const write = (runtime: WorkbookRuntime, input: string, row = 0, col = 0) => runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
const value = (runtime: WorkbookRuntime, row = 0, col = 0) => runtime.snapshot().cell(sheetId, {row, col})?.value;
function probe(seen: NumericBackend[]): FormulaFunctionPack {
  return {functions: [{id: "backendprobe", canonicalName: "BACKENDPROBE", category: "test", impl: (_args, ctx) => {
    seen.push(ctx.numeric); return ctx.numeric.fromNumber(2);
  }}]};
}

it("captures distinct immutable runtime backends and isolates supplied method replacement", async () => {
  const seen: NumericBackend[] = [], pack = probe(seen), supplied = {...numberBackend};
  const first = createWorkbookRuntime({numericBackend: supplied, formulaFunctionPacks: [pack]}, () => {});
  supplied.fromNumber = n => numberBackend.fromNumber(n + 100);
  const second = createWorkbookRuntime({numericBackend: supplied, formulaFunctionPacks: [pack]}, () => {});
  const defaults = [createWorkbookRuntime({formulaFunctionPacks: [pack]}, () => {}), createWorkbookRuntime({formulaFunctionPacks: [pack]}, () => {})];
  try {
    for (const runtime of [first, second, ...defaults]) expect((await write(runtime, "=BACKENDPROBE()")).status).toBe("committed");
    expect([first, second, ...defaults].map(runtime => value(runtime))).toEqual([2, 102, 2, 2].map(value => ({kind: "number", value})));
    expect(new Set(seen).size).toBe(4); expect(Object.isFrozen(numberBackend)).toBe(true);
    for (const backend of seen) {
      expect(backend).not.toBe(supplied); expect(backend).not.toBe(numberBackend);
      expect(Object.isFrozen(backend)).toBe(true); expect(Object.getPrototypeOf(backend)).toBeNull();
      expect(() => {(backend as {fromNumber: NumericBackend["fromNumber"]}).fromNumber = supplied.fromNumber;}).toThrow();
    }
  } finally {for (const runtime of [first, second, ...defaults]) runtime.dispose();}
});

it("owns host parser results before publication and normalizes null cell formula results", async () => {
  const retained = {kind: "number" as const, value: 9};
  const parseInput = vi.fn(() => retained);
  const supplied = {...numberBackend, parseInput};
  const pack: FormulaFunctionPack = {functions: [{id: "parsed", canonicalName: "PARSED", category: "test", impl: (_args, ctx) => ctx.numeric.parseInput("9")} ]};
  const runtime = createWorkbookRuntime({numericBackend: supplied, formulaFunctionPacks: [pack]}, () => {}), listener = vi.fn();
  try {
    expect((await write(runtime, "9", 1)).status).toBe("committed");
    expect((await write(runtime, "=PARSED()")).status).toBe("committed"); expect(parseInput).toHaveBeenCalled();
    const before = runtime.snapshot(); runtime.subscribe(listener);
    Object.assign(supplied, {parseInput: () => numberBackend.fromNumber(99)}); retained.value = 99;
    expect(value(runtime)).toEqual({kind: "number", value: 9}); expect(runtime.snapshot()).toBe(before);
    expect(listener).not.toHaveBeenCalled(); expect(value(runtime, 1)).toEqual({kind: "number", value: 9});
    const text = createWorkbookRuntime({numericBackend: {...numberBackend, parseInput: () => null}, formulaFunctionPacks: [pack]}, () => {});
    try {await write(text, "=PARSED()"); expect(value(text)).toEqual({kind: "number", value: 0});} finally {text.dispose();}
  } finally {runtime.dispose();}
});

it("keeps each runtime backend through shared pack captures, no-op installation, and exact history", async () => {
  const seen: NumericBackend[] = [], pack = probe(seen), token = captureWorkbookFormulaFunctionPacks([pack]);
  const runtime = createWorkbookRuntime({numericBackend: {...numberBackend, fromNumber: n => numberBackend.fromNumber(n + 10)}}, () => {});
  const other = createWorkbookRuntime({}, () => {});
  try {
    await write(runtime, "=BACKENDPROBE()"); const before = runtime.snapshot();
    const installed = await runtime.setFormulaFunctionPacks(token);
    expect(installed.status).toBe("committed"); if (installed.status !== "committed") throw Error("Expected installation");
    const after = runtime.snapshot(), owned = seen.at(-1);
    expect(value(runtime)).toEqual({kind: "number", value: 12});
    await other.setFormulaFunctionPacks(token); await write(other, "=BACKENDPROBE()");
    expect(value(other)).toEqual({kind: "number", value: 2}); expect(seen.at(-1)).not.toBe(owned);
    expect((await runtime.setFormulaFunctionPacks([pack])).status).toBe("unchanged"); expect(runtime.snapshot()).toBe(after);
    await runtime.restore(installed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(installed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
    await write(runtime, "=BACKENDPROBE()", 1); expect(seen.at(-1)).toBe(owned);
  } finally {runtime.dispose(); other.dispose();}
});

it("reconstructs and imports custom formula results using host configuration outside the document", async () => {
  const numericBackend: NumericBackend = {...numberBackend, add: (a, b) => numberBackend.fromNumber(a.value + b.value + 10)};
  const runtime = createWorkbookRuntime({numericBackend}, () => {});
  try {
    await write(runtime, "=1+2"); expect(value(runtime)).toEqual({kind: "number", value: 13});
    const document = runtime.snapshot().document(), serialized = JSON.parse(JSON.stringify(document));
    expect(serialized).not.toHaveProperty("numericBackend"); expect(serialized.settings).not.toHaveProperty("numericBackend");
    expect(loadWorkbookRuntime(serialized, {}, () => {})).toMatchObject({status: "rejected"});
    const {results, ...authored} = serialized;
    const loaded = loadWorkbookRuntime(serialized, {numericBackend}, () => {});
    const imported = importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, {numericBackend}, () => {});
    for (const outcome of [loaded, imported]) {
      expect(outcome.status).toBe("loaded"); if (outcome.status !== "loaded") throw Error(outcome.message);
      try {
        expect(value(outcome.runtime)).toEqual({kind: "number", value: 13});
        if (outcome === loaded) expect(outcome.runtime.snapshot().document()).toEqual(document);
        await write(outcome.runtime, "=2+3", 1); expect(value(outcome.runtime, 1)).toEqual({kind: "number", value: 15});
      } finally {outcome.runtime.dispose();}
    }
  } finally {runtime.dispose();}
});

it("uses captured numeric services for series generation and temporal input parsing", async () => {
  const numericBackend: NumericBackend = {...numberBackend, fromNumber: n => numberBackend.fromNumber(n + 10)};
  const runtime = createWorkbookRuntime({numericBackend}, () => {});
  try {
    await write(runtime, "1");
    expect((await runtime.execute({kind: "range.fill", sheetId, range: range(0, 1), options: {kind: "series", direction: "down", seriesType: "number", step: 1}})).status).toBe("committed");
    expect(value(runtime, 1)).toEqual({kind: "number", value: 12});
    await write(runtime, "2", 1);
    expect((await runtime.execute({kind: "range.autofill", sheetId, source: range(0, 1), target: {row: 2, col: 0}})).status).toBe("committed");
    expect(value(runtime, 2)).toEqual({kind: "number", value: 13});
    await write(runtime, "2024-01-01", 4);
    expect(value(runtime, 4)).toEqual({kind: "number", value: 45302});
    expect((await runtime.execute({kind: "range.fill", sheetId, range: range(4, 5), options: {kind: "series", direction: "down", seriesType: "date", step: 1}})).status).toBe("committed");
    expect(value(runtime, 5)).toEqual({kind: "number", value: 45313});
  } finally {runtime.dispose();}
});

it("uses the same captured backend in validation and conditional-format formula reads", async () => {
  const seen: NumericBackend[] = [], pack = probe(seen);
  const runtime = createWorkbookRuntime({numericBackend: {...numberBackend, fromNumber: () => numberBackend.fromNumber(0)}, formulaFunctionPacks: [pack]}, () => {});
  try {
    await write(runtime, "=BACKENDPROBE()", 0, 1); const owned = seen.at(-1);
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0)],
      condition: {kind: "customFormula", formula: "=BACKENDPROBE()", formulaAnchor: point}, allowBlank: false, invalidBehavior: "reject"}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(await write(runtime, "entry")).toMatchObject({status: "rejected", code: "dataValidation"}); expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [range(0)],
      condition: {type: "formula", formula: "=BACKENDPROBE()"}, format: {bold: true}}})).status).toBe("committed");
    expect(runtime.snapshot().format(sheetId, point).format?.bold).toBeUndefined();
    expect(seen.length).toBeGreaterThan(2); expect(seen.every(item => item === owned)).toBe(true);
  } finally {runtime.dispose();}
});

it.each([false, true])("uses the captured backend for Pivot execution and native reconstruction (host executor: %s)", async host => {
  const add = vi.fn((a: {value: number}, b: {value: number}) => numberBackend.fromNumber(a.value + b.value + 10));
  const numericBackend: NumericBackend = {...numberBackend, add};
  const received: NumericBackend[] = [];
  const executor: PivotComputationExecutor = {execute(input, options) {
    expect(input.numericBackend).toBeDefined(); received.push(input.numericBackend!);
    expect(Object.isFrozen(input.numericBackend)).toBe(true);
    return synchronousPivotComputationExecutor.execute(input, options);
  }};
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, numericBackend, ...(host ? {pivotComputationExecutor: executor} : {})}, () => {});
  try {
    for (const [row, input] of ["Amount", "1", "2"].entries()) await write(runtime, input, row);
    const outcome = await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
      source: {kind: "range", sheetId, range: range(0, 2), fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}});
    expect(outcome.status, JSON.stringify(outcome)).toBe("committed"); expect(add).toHaveBeenCalled();
    const document = runtime.snapshot().document();
    expect(document.results.pivots["pivot-1"].result.cells.some(cell => cell.value && typeof cell.value === "object" && cell.value.kind === "number" && cell.value.value > 3)).toBe(true);
    expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected"});
    const loaded = loadWorkbookRuntime(document, {numericBackend}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(document);} finally {loaded.runtime.dispose();}
    if (host) expect(received.length).toBeGreaterThan(0);
  } finally {runtime.dispose();}
});

it("uses custom numeric member identities consistently for slicer reads, selections, and imports", async () => {
  const numericBackend: NumericBackend = {...numberBackend, toCanonicalString: n => String(n.value + 100)};
  const runtime = createWorkbookRuntime({rows: 12, cols: 12, numericBackend}, () => {});
  try {
    for (const [row, input] of ["Amount", "1", "2"].entries()) await write(runtime, input, row);
    expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
      source: {kind: "range", sheetId, range: range(0, 2), fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["amount"], columnFieldIds: [], filters: [], measures: [{id: "count", sourceFieldId: "amount", caption: "Count", summarizeBy: "count"}]}})).status).toBe("committed");
    expect((await runtime.execute({kind: "slicer.create", definition: {sheetId, name: "Amounts", zIndex: 0,
      anchor: {cell: {row: 8, col: 0}, offsetX: 0, offsetY: 0, width: 200, height: 100},
      slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1"]}}})).status).toBe("committed");
    expect(runtime.snapshot().slicerMembers("object-1")?.members.map(member => member.key)).toEqual(["number:101", "number:102"]);
    expect(runtime.snapshot().pivotMembers("pivot-1", "amount", "source")?.members.map(member => member.value))
      .toEqual([1, 2].map(value => ({kind: "number", value})));
    const selected = await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 2}]});
    expect(selected.status, JSON.stringify(selected)).toBe("committed");
    const after = runtime.snapshot();
    expect(after.slicerMembers("object-1")?.members.map(member => member.selected)).toEqual([false, true]);
    expect(after.document().sheetObjects["object-1"]).toMatchObject({slicer: {selectedMemberKeys: ["number:102"]}});
    const {results, ...authored} = after.document();
    const loaded = loadWorkbookRuntime(after.document(), {numericBackend}, () => {});
    const imported = importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, {numericBackend}, () => {});
    for (const result of [loaded, imported]) {
      expect(result.status).toBe("loaded"); if (result.status !== "loaded") throw Error(result.message);
      try {
        expect(result.runtime.snapshot().slicerMembers("object-1")).toEqual(after.slicerMembers("object-1"));
        expect((await result.runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 2}]})).status).toBe("unchanged");
      } finally {result.runtime.dispose();}
    }
  } finally {runtime.dispose();}
});
