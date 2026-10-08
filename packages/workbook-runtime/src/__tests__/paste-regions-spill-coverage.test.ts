import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
it.each([false, true])("replaces a spill covered by separate pasted regions independent of their order (reverse=%s)", async reverse => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "=SEQUENCE(2)"}, {row: 0, col: 4, input: "7"}, {row: 1, col: 4, input: "8"},
    ]});
    const sources = (reverse ? [1, 0] : [0, 1]).map(row => runtime.snapshot().captureRange(sheetId, {start: {row, col: 4}, end: {row, col: 4}}));
    expect((await runtime.execute({kind: "range.pasteRegions", sources, targetSheetId: sheetId, targetStart: {row: 0, col: 0}})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 8});
  } finally {runtime.dispose();}
});
it("rejects a partial spill footprint without publishing earlier regions", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "=SEQUENCE(3)"}, {row: 0, col: 4, input: "7"}, {row: 2, col: 4, input: "8"},
    ]});
    const sources = [0, 2].map(row => runtime.snapshot().captureRange(sheetId, {start: {row, col: 4}, end: {row, col: 4}}));
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    expect(await runtime.execute({kind: "range.pasteRegions", sources, targetSheetId: sheetId, targetStart: {row: 0, col: 0}})).toMatchObject({status: "rejected", code: "invalidRangeCopy"});
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  } finally {runtime.dispose();}
});
