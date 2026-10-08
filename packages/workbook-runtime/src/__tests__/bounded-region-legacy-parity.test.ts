import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("stops current-region discovery once its growing bounds exceed a cell limit", async () => {
  const runtime = createWorkbookRuntime({rows: 15, cols: 15}, () => {}), sheetId = "sheet-1";
  async function write(row: number, col: number) {
    const before = runtime.snapshot();
    const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input: "x"}]});
    if (row === 7 && col === 7 && before.cell(sheetId, {row, col})?.input === "x") {
      expect(result.status).toBe("unchanged"); expect(runtime.snapshot()).toBe(before); return;
    }
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
  }
  try {
    for (let row = 0; row < 15; row++) await write(row, 7);
    for (let col = 0; col < 15; col++) await write(7, col);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const snapshot of [runtime.snapshot(), loaded.runtime.snapshot()]) {
        const full = snapshot.currentRegion(sheetId, {row: 7, col: 7});
        expect(full).toEqual({start: {row: 0, col: 0}, end: {row: 14, col: 14}});
        const bounded = snapshot.currentRegionWithinCellLimit(sheetId, {row: 7, col: 7}, 20);
        expect(bounded.exceededCellLimit).toBe(true);
        if (!bounded.exceededCellLimit) throw Error("Expected area limit");
        expect(bounded.partialRange).not.toEqual(full);
        expect((bounded.partialRange.end.row - bounded.partialRange.start.row + 1)
          * (bounded.partialRange.end.col - bounded.partialRange.start.col + 1)).toBeGreaterThan(20);
        expect(bounded.partialRange).toEqual({start: {row: 0, col: 6}, end: {row: 14, col: 7}});
        expect(bounded.range).toBeNull();
        expect(Object.isFrozen(bounded.partialRange)).toBe(true);
        expect(Object.isFrozen(bounded.partialRange.start)).toBe(true);
        expect(Object.isFrozen(bounded.partialRange.end)).toBe(true);
      }
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
