import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand} from "../index";

it("rejects unknown deletion fields at every coordinate level and rolls back a malformed batch", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {}), sheetId = "sheet-1";
  const base = {kind: "range.shiftCells" as const, sheetId, operation: "delete" as const, axis: "row" as const,
    range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}};
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "remove"}, {row: 1, col: 0, input: "survive"}]})).status).toBe("committed");
    const before = runtime.snapshot(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    try {
      for (const input of [{...base, extra: true}, {...base, range: {...base.range, extra: true}},
        ...(["start", "end"] as const).map(key => ({...base, range: {...base.range, [key]: {...base.range[key], extra: true}}})),
        {...base, range: Object.assign([], base.range)}, {...base, range: {...base.range, start: Object.assign([], base.range.start)}}]) {
        expect(await runtime.execute(input as WorkbookCommand)).toMatchObject({status: "rejected", code: "invalidCellShift"});
        expect(runtime.snapshot()).toBe(before); expect(listener).not.toHaveBeenCalled();
      }
      expect(await runtime.execute({kind: "workbook.batch", commands: [{kind: "cells.write", sheetId, writes: [{row: 3, col: 3, input: "temporary"}]},
        {...base, extra: true} as WorkbookCommand & typeof base]})).toMatchObject({status: "rejected", code: "invalidCellShift"});
      expect(runtime.snapshot()).toBe(before); expect(listener).not.toHaveBeenCalled();
      expect((await runtime.execute(base)).status).toBe("committed"); expect(runtime.snapshot().cellEditorInput(sheetId, {row: 0, col: 0})).toBe("survive");
    } finally {unsubscribe();}
  } finally {runtime.dispose();}
});
