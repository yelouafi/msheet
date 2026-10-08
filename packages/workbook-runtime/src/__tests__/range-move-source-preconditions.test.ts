import {expect, expectTypeOf, it, vi} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";
it("rejects caller-supplied source identity or revision before moving cells", async () => {
  type Move = Extract<WorkbookCommand, {kind: "range.move"}>;
  expectTypeOf<Extract<keyof Move, "sourceRuntimeIdentity" | "sourceRuntimeRevision">>().toEqualTypeOf<never>();
  const runtime = createWorkbookRuntime({rows: 6, cols: 6}, () => {}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "source"}]})).status).toBe("committed");
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    try {
      for (const precondition of [{sourceRuntimeIdentity: "foreign-runtime"}, {sourceRuntimeRevision: before.revision - 1}]) {
        expect(await runtime.execute({kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId,
          sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: {row: 2, col: 2}, ...precondition} as unknown as WorkbookCommand))
          .toMatchObject({status: "rejected", code: "invalidRangeMove"});
        expect(runtime.snapshot()).toBe(before); expect(notify).not.toHaveBeenCalled();
      }
    } finally {stop();}
  } finally {runtime.dispose();}
});
