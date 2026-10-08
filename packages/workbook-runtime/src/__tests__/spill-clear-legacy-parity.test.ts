import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1", anchor = {row: 0, col: 0}, child = {row: 1, col: 0};
const footprint = {start: anchor, end: child}, options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, ...options}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...anchor, input: "=SEQUENCE(2,1)"}]})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, anchor)?.spill).toEqual({kind: "anchor", width: 1, height: 2});
  expect(runtime.snapshot().cell(sheetId, child)?.spill).toEqual({kind: "child", anchor});
  return runtime;
}
it.each(["cells.clearContent", "cells.clearAll", "cells.clearFormatting"] as const)("rejects an original spill-child %s clear with full semantic context and no publication", async kind => {
  const runtime = await fixture();
  try {
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    const outcome = await runtime.execute({kind, sheetId, ranges: [{start: child, end: child}]}); stop();
    expect(outcome).toMatchObject({status: "rejected", code: "spillChildDestination", spill: {sheetId, coord: child, anchor, range: footprint}});
    expect(Object.isFrozen(outcome)).toBe(true);
    if (outcome.status !== "rejected") throw Error("Expected rejection");
    expect(Object.isFrozen(outcome.spill?.range.start)).toBe(true);
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect(runtime.snapshot().revision).toBe(before.revision);
    expect(notify).not.toHaveBeenCalled();
    const batch = await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 4, col: 3, input: "Must roll back"}]},
      {kind, sheetId, ranges: [{start: child, end: child}]},
    ]});
    expect(batch).toMatchObject({status: "rejected", code: "spillChildDestination", spill: {sheetId, coord: child, anchor, range: footprint}});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it.each([
  ["anchor", "cells.clearContent", {start: anchor, end: anchor}],
  ["complete footprint", "cells.clearAll", footprint],
] as const)("clears the original %s and removes generated cells with exact history and reload", async (_name, kind, range) => {
  const runtime = await fixture();
  try {
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    const outcome = await runtime.execute({kind, sheetId, ranges: [range]}); stop();
    expect(outcome.status).toBe("committed"); expect(notify).toHaveBeenCalledOnce();
    expect(runtime.snapshot().revision).toBe(before.revision + 1);
    const after = runtime.snapshot();
    for (const coord of [anchor, child]) expect(after.cell(sheetId, coord)).toBeUndefined();
    if (outcome.status !== "committed") throw Error("Expected clear");
    for (const [direction, expected] of [["undo", before], ["redo", after]] as const) {
      expect((await runtime.restore(outcome.commit.history, direction)).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(expected.document());
      for (const coord of [anchor, child]) expect(runtime.snapshot().cell(sheetId, coord)).toEqual(expected.cell(sheetId, coord));
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(expected.document())), options, () => {});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw Error("Expected reload");
      try {
        expect(loaded.runtime.snapshot().document()).toEqual(expected.document());
        for (const coord of [anchor, child]) expect(loaded.runtime.snapshot().cell(sheetId, coord)).toEqual(expected.cell(sheetId, coord));
      } finally {loaded.runtime.dispose();}
    }
  } finally {runtime.dispose();}
});
