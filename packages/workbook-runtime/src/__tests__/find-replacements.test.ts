import { expect, it } from "vitest";
import { createWorkbookRuntime } from "../index";
it("returns captured replacement inputs and occurrence counts without changing cells", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "ab ab"}]});
  const before = runtime.snapshot(), result = before.findReplacements({query: "ab", replacement: "$&"});
  expect(result).toMatchObject([{input: "$& $&", count: 2, match: {input: "ab ab", address: "A1"}}]);
  expect(before.findReplacements({query: "ab", replacement: "", replaceAllOccurrences: false})).toMatchObject([{input: " ab", count: 1}]);
  expect(before.findReplacements({query: "ab", replacement: "ab"})).toMatchObject([{input: "ab ab", count: 0}]);
  expect(runtime.snapshot()).toBe(before); expect(Object.isFrozen(result[0].match)).toBe(true);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "changed"}]});
  expect(before.findReplacements({query: "ab", replacement: "x"})).toHaveLength(1);
  expect(runtime.snapshot().findReplacements({query: "ab", replacement: "x"})).toEqual([]);
});
