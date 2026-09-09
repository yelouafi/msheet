import {expect, expectTypeOf, it, vi} from "vitest";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {createWorkbookRuntime} from "../index";

it("owns merge and defined-name read models behind the semantic snapshot facade", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "42"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "name.setRange", sheetId, name: "OwnedValue", start: {row: 2, col: 0}, end: {row: 2, col: 0}})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "reject"})).status).toBe("committed");
    const before = runtime.snapshot(), region = Object.values(before.sheet(sheetId).merges)[0];
    const named = before.definedNameValue(getNamedRangeStorageKey("OwnedValue"), sheetId, {row: 0, col: 0});
    expect(named).toEqual({kind: "scalar", value: {kind: "number", value: 42}});
    if (named?.kind !== "scalar" || !named.value || typeof named.value !== "object" || named.value.kind !== "number") throw Error("Expected numeric name");
    expectTypeOf(region).toMatchTypeOf<{readonly start: {readonly row: number; readonly col: number}; readonly end: {readonly row: number; readonly col: number}}>();
    if (false) {
      // @ts-expect-error Published merge geometry is deeply read-only.
      region.end.col = 7;
      // @ts-expect-error Published name scalar values are deeply read-only.
      named.value.value = 99;
    }
    const listener = vi.fn(), stop = runtime.subscribe(listener);
    try {
      expect(() => {(region.end as {col: number}).col = 7;}).toThrow();
      expect(() => {(named.value as {value: number}).value = 99;}).toThrow();
      expect(Object.values(before.sheet(sheetId).merges)[0].end.col).toBe(1);
      expect(before.definedNameValue(getNamedRangeStorageKey("OwnedValue"), sheetId, {row: 0, col: 0})).toEqual(named);
      expect(Object.isFrozen(runtime)).toBe(true); expect(Object.isFrozen(before)).toBe(true);
      for (const property of ["read", "prepare", "getFormulaFunctionRegistry", "getNumericBackend", "getRuntimeIdentity"])
        expect(Reflect.get(runtime, property)).toBeUndefined();
      expect(runtime.snapshot()).toBe(before); expect(listener).not.toHaveBeenCalled();
      expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "9"}]})).status).toBe("committed");
      expect(runtime.snapshot().definedNameValue(getNamedRangeStorageKey("OwnedValue"), sheetId, {row: 0, col: 0}))
        .toEqual({kind: "scalar", value: {kind: "number", value: 9}});
      expect(before.definedNameValue(getNamedRangeStorageKey("OwnedValue"), sheetId, {row: 0, col: 0})).toEqual(named);
      expect(listener).toHaveBeenCalledTimes(1);
    } finally {stop();}
  } finally {runtime.dispose();}
});
