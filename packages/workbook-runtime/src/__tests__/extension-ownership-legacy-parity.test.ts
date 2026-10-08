import {expect, it, vi} from "vitest";
import {createArrayValue} from "@msheet/formula/reference-value";
import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";

const sheetId = "sheet-1";
const write = (input: string, row = 0): WorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]});

it("owns constructor function definitions without exposing the mutable registry", async () => {
  const definition = {id: "owned_public", canonicalName: "OWNED_PUBLIC", category: "test", impl: () => "stable"};
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [{functions: [definition]}]}, () => {});
  try {
    const before = runtime.snapshot(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    try {
      definition.impl = () => "hostile";
      expect(runtime.snapshot()).toBe(before); expect(listener).not.toHaveBeenCalled();
      expect(Reflect.get(runtime, "getFormulaFunctionRegistry")).toBeUndefined();
      expect(Reflect.get(runtime, "registry")).toBeUndefined();
      expect(Object.isFrozen(runtime)).toBe(true);
      expect((await runtime.execute(write("=OWNED_PUBLIC()"))).status).toBe("committed");
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toBe("stable");
      expect(listener).toHaveBeenCalledTimes(1);
    } finally {unsubscribe();}
  } finally {runtime.dispose();}
});

it("owns pack metadata and atomically detects reused-input semantic changes", async () => {
  const firstImpl = () => "first", secondImpl = () => "second";
  const definition = {id: "versioned_host", canonicalName: "VERSIONED_HOST", category: "test", impl: firstImpl};
  const pack = {name: "version-one", functions: [definition], localeBundles: [{locale: "en" as const,
    functions: {versioned_host: {parseNames: ["VersionOne"]}}}]};
  const packs = [pack], runtime = createWorkbookRuntime({formulaFunctionPacks: packs}, () => {});
  try {
    const initial = runtime.snapshot();
    pack.name = "version-two"; definition.canonicalName = "VERSIONED_HOST_TWO"; definition.impl = secondImpl;
    pack.localeBundles[0].functions.versioned_host.parseNames[0] = "VersionTwo";
    expect(runtime.snapshot()).toBe(initial);
    expect((await runtime.execute(write("=VersionOne()"))).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toBe("first");
    expect((await runtime.execute(write("=VersionTwo()", 1))).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toMatchObject({kind: "error", type: "#NAME?"});
    const before = runtime.snapshot(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    const installed = await runtime.setFormulaFunctionPacks(packs);
    expect(installed.status).toBe("committed"); if (installed.status !== "committed") throw Error(JSON.stringify(installed));
    expect(runtime.snapshot().revision).toBe(before.revision + 1); expect(listener).toHaveBeenCalledTimes(1); unsubscribe();
    const after = runtime.snapshot();
    expect((await runtime.restore(installed.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(installed.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
    expect((await runtime.execute(write("=VERSIONED_HOST_TWO()", 2))).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.value).toBe("second");
    expect((await runtime.execute(write("=VersionTwo()", 3))).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.value).toBe("second");
    const stable = runtime.snapshot(), unchangedListener = vi.fn(), stop = runtime.subscribe(unchangedListener);
    try {
      expect((await runtime.setFormulaFunctionPacks([{name: "version-two", functions: [{id: "versioned_host",
        canonicalName: "VERSIONED_HOST_TWO", category: "test", impl: secondImpl}],
        localeBundles: [{locale: "en", functions: {versioned_host: {parseNames: ["VersionTwo"]}}}]}])).status).toBe("unchanged");
      expect(runtime.snapshot()).toBe(stable);
      expect(() => runtime.setFormulaFunctionPacks([{functions: [
        {id: "duplicate", canonicalName: "DUPLICATE_ONE", category: "test", impl: firstImpl},
        {id: "duplicate", canonicalName: "DUPLICATE_TWO", category: "test", impl: secondImpl},
      ]}])).toThrow(/Duplicate formula function id/);
      expect(runtime.snapshot()).toBe(stable); expect(unchangedListener).not.toHaveBeenCalled();
      expect(before.cell(sheetId, {row: 0, col: 0})?.value).toBe("first");
    } finally {stop();}
  } finally {runtime.dispose();}
});

it("owns trusted scalar and spill results and validates malformed results", async () => {
  const scalar = {kind: "number" as const, value: 7}, spill = {kind: "number" as const, value: 11};
  const pack: FormulaFunctionPack = {functions: [
    {id: "retained_scalar", canonicalName: "RETAINED_SCALAR", category: "test", impl: () => scalar},
    {id: "retained_spill", canonicalName: "RETAINED_SPILL", category: "test", impl: () => createArrayValue({height: 1, width: 2, values: [[spill, "tail"]]})},
    {id: "invalid_result", canonicalName: "INVALID_RESULT", category: "test", impl: () => ({hostile: true}) as never},
  ]};
  const runtime = createWorkbookRuntime({rows: 4, cols: 4, formulaFunctionPacks: [pack]}, () => {});
  try {
    expect((await runtime.execute(write("=RETAINED_SCALAR()"))).status).toBe("committed");
    expect((await runtime.execute(write("=RETAINED_SPILL()", 1))).status).toBe("committed");
    const before = runtime.snapshot(), document = before.document(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    try {
      scalar.value = 70; spill.value = 110;
      expect(runtime.snapshot()).toBe(before); expect(before.document()).toEqual(document); expect(listener).not.toHaveBeenCalled();
      expect(before.cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
      expect(before.cell(sheetId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 11});
      expect(before.cell(sheetId, {row: 1, col: 1})?.value).toBe("tail");
      expect((await runtime.execute(write("=INVALID_RESULT()", 2))).status).toBe("committed");
      expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.value).toMatchObject({kind: "error", type: "#VALUE!"});
      expect(before.document()).toEqual(document);
    } finally {unsubscribe();}
  } finally {runtime.dispose();}
});

it.each([
  {case: "nonfinite scalar", result: {kind: "number", value: NaN}},
  {case: "zero-width array", result: {kind: "array", height: 1, width: 0, values: [[]]}},
  {case: "invalid array member", result: {kind: "array", height: 1, width: 2, values: [["first", {hostile: true}]]}},
  {case: "invalid array row", result: {kind: "array", height: 1, width: 2, values: [{hostile: true}]}},
])("publishes VALUE for $case without a partial spill", async ({result}) => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4, formulaFunctionPacks: [{functions: [
    {id: "bad", canonicalName: "BAD", category: "test", impl: () => result as never},
  ]}]}, () => {});
  try {
    const before = runtime.snapshot(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    try {
      const outcome = await runtime.execute({kind: "cells.write", sheetId, writes: [
        {row: 0, col: 0, input: "=BAD()"}, {row: 2, col: 0, input: "valid neighbor"},
      ]});
      expect(outcome.status).toBe("committed"); if (outcome.status !== "committed") throw Error(JSON.stringify(outcome));
      const after = runtime.snapshot();
      expect(after.cell(sheetId, {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: "#VALUE!"});
      expect(after.cell(sheetId, {row: 0, col: 1})).toBeUndefined();
      expect(after.cell(sheetId, {row: 2, col: 0})?.value).toBe("valid neighbor");
      expect(listener).toHaveBeenCalledTimes(1);
      expect((await runtime.restore(outcome.commit.history, "undo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(before.document());
      expect((await runtime.restore(outcome.commit.history, "redo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(after.document());
    } finally {unsubscribe();}
  } finally {runtime.dispose();}
});

it("compares captured environments against the queued base without rerunning equivalent functions", async () => {
  const firstImpl = vi.fn(() => "first"), secondImpl = vi.fn(() => "second");
  const packs = (impl: typeof firstImpl): FormulaFunctionPack[] => [{functions: [{id: "version", canonicalName: "VERSION", category: "test", impl}]}];
  const runtime = createWorkbookRuntime({formulaFunctionPacks: packs(firstImpl)}, () => {});
  try {
    expect((await runtime.execute(write("=VERSION()"))).status).toBe("committed");
    const calls = firstImpl.mock.calls.length, before = runtime.snapshot();
    expect((await runtime.setFormulaFunctionPacks(packs(firstImpl))).status).toBe("unchanged");
    expect(runtime.snapshot()).toBe(before); expect(firstImpl).toHaveBeenCalledTimes(calls);
    const second = runtime.setFormulaFunctionPacks(packs(secondImpl));
    const first = runtime.setFormulaFunctionPacks(packs(firstImpl));
    expect((await second).status).toBe("committed"); expect((await first).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toBe("first");
    const install = runtime.setFormulaFunctionPacks(packs(secondImpl));
    const duplicate = runtime.setFormulaFunctionPacks(packs(secondImpl));
    expect((await install).status).toBe("committed"); const count = secondImpl.mock.calls.length;
    expect((await duplicate).status).toBe("unchanged"); expect(secondImpl).toHaveBeenCalledTimes(count);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toBe("second");
  } finally {runtime.dispose();}
});
