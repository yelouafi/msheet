import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1";
it("rejects duplicate removal across a merged ordinary body without changing the repeated row", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    for (const [row, input] of [[0, "A"], [1, "x"], [2, "x"]] as const)
      expect((await runtime.execute({kind: "cells.edit", sheetId, row, col: 0, input})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.merge", sheetId, range: {start: {row: 1, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"})).status).toBe("committed");
    const before = runtime.snapshot();
    const result = await runtime.execute({kind: "range.removeDuplicates", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, hasHeaders: true, columnIndexes: [0]});
    expect(result).toMatchObject({status: "rejected", code: "invalidRemoveDuplicates"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.input).toBe("x");
  } finally {runtime.dispose();}
});
it("keeps boolean and literal text comparison values distinct while matching case-insensitive text", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "TRUE"},
      {row: 1, col: 0, input: "true", interpretation: "text"},
      {row: 2, col: 0, input: "TRUE"},
      {row: 3, col: 0, input: "TRUE", interpretation: "text"},
    ]})).status).toBe("committed");
    expect([0, 1, 2, 3].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual([true, "true", true, "TRUE"]);
    const result = await runtime.execute({kind: "range.removeDuplicates", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}}, hasHeaders: false, columnIndexes: [0]});
    expect(result.status).toBe("committed");
    expect(result.duplicateRemovals?.[0]).toMatchObject({removedRowCount: 2, uniqueRowCount: 2});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toBe(true);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toBe("true");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})).toBeUndefined();
  } finally {runtime.dispose();}
});
