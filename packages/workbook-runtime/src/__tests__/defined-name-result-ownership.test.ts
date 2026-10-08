import {expect, it, vi} from "vitest";
import {getNamedRangeStorageKey} from "@msheet/core/named-ranges";
import {createWorkbookRuntime} from "../index";
import {inaccessibleFormulaResult} from "./helpers/inaccessible-formula-result";

it.each([
  {case: "undefined scalar", value: undefined},
  {case: "unknown scalar", value: {hostile: true}},
  {case: "nonfinite scalar", value: {kind: "number", value: NaN}},
  {case: "invalid scalar array member", value: {kind: "array", height: 1, width: 1, values: [[{hostile: true}]]}},
  {case: "invalid scalar array row", value: {kind: "array", height: 1, width: 1, values: [{hostile: true}]}},
  {case: "zero-width array", value: {kind: "array", height: 1, width: 0, values: [[]]}},
])("reads $case as an owned name error without changing workbook state", async ({value}) => {
  const sheetId = "sheet-1", cell = {row: 0, col: 0};
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [{functions: [{id: "bad", canonicalName: "BAD", category: "test", impl: () => value as never}]}]}, () => {});
  try {
    expect((await runtime.execute({kind: "name.setFormula", name: "Broken", sheetId, baseCell: cell, refersTo: "=BAD()"})).status).toBe("committed");
    const before = runtime.snapshot(), document = before.document(), listener = vi.fn(), stop = runtime.subscribe(listener);
    try {
      const result = before.definedNameValue(getNamedRangeStorageKey("Broken"), sheetId, cell);
      expect(result).toEqual({kind: "scalar", value: {kind: "error", type: "#VALUE!"}});
      expect(Object.isFrozen(result)).toBe(true);
      if (result?.kind !== "scalar") throw Error("Expected scalar error");
      expect(Object.isFrozen(result.value)).toBe(true);
      expect(Reflect.set(result.value as object, "type", "hostile")).toBe(false);
      expect(runtime.snapshot()).toBe(before); expect(before.document()).toEqual(document); expect(listener).not.toHaveBeenCalled();
      expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "=Broken"}]})).status).toBe("committed");
      expect(runtime.snapshot().cell(sheetId, cell)?.value).toEqual(result.value);
    } finally {stop();}
  } finally {runtime.dispose();}
});

it("keeps an unexpected host read failure separate from malformed result data", async () => {
  const sheetId = "sheet-1", cell = {row: 0, col: 0};
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [{functions: [{id: "broken", canonicalName: "BROKEN", category: "test", impl: inaccessibleFormulaResult}]}]}, () => {});
  try {
    expect((await runtime.execute({kind: "name.setFormula", name: "HostResult", sheetId, baseCell: cell, refersTo: "=BROKEN()"})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(() => before.definedNameValue(getNamedRangeStorageKey("HostResult"), sheetId, cell)).toThrow("Host result unavailable");
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "later"}]})).status).toBe("committed");
  } finally {runtime.dispose();}
});
