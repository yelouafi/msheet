import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("does not manually hide the last effectively visible row", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    // A real no-header filter replaces the removed raw filtered-row setter.
    // Its result is exactly the original twenty-row mask, excluding row3.
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "keep"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 19, col: 0}}, hasHeaders: false, criteria: {0: {type: "nonBlank"}}})).status).toBe("committed");
    const filteredRows = Object.fromEntries(Array.from({length: 20}, (_, row) => row).filter(row => row !== 3).map(row => [row, true]));
    expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual(filteredRows);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    try {
      for (const subject of [runtime, loaded.runtime]) {
        const before = subject.snapshot();
        expect((await subject.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 3, hidden: true}]})).status).toBe("rejected");
        expect(subject.snapshot()).toBe(before);
        expect(subject.snapshot().sheet(sheetId).hiddenRows[3]).toBeUndefined();
      }
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it.each(["row", "column"] as const)("retains a visible %s for explicit and range hiding commands", async axis => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    const hidden = await runtime.execute({kind: "sheet.setAxisRangeVisibility", sheetId, axis, ranges: [{start: 0, end: 2}], hidden: true});
    expect(hidden.status).toBe("committed");
    const before = runtime.snapshot();
    for (const command of [
      {kind: "sheet.setAxisVisibility" as const, sheetId, axis, writes: [{index: 3, hidden: true}]},
      {kind: "sheet.setAxisRangeVisibility" as const, sheetId, axis, ranges: [{start: 3, end: 3}], hidden: true},
    ]) {
      expect((await runtime.execute(command)).status).toBe("rejected");
      expect(runtime.snapshot()).toBe(before);
    }
    // Swapping the remaining visible entry in one command is still legal.
    const swapped = await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis, writes: [{index: 2, hidden: false}, {index: 3, hidden: true}]});
    expect(swapped.status).toBe("committed");
    if (swapped.status !== "committed") throw new Error("Expected visibility swap");
    const after = runtime.snapshot().document();
    await runtime.restore(swapped.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(swapped.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it.each(["row", "column"] as const)("includes collapsed %s outlines in the last-visible guard", async axis => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    expect((await runtime.execute({kind: "outline.create", sheetId, axis, start: 0, end: 2, collapsed: true})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "sheet.setAxisRangeVisibility", sheetId, axis, ranges: [{start: 3, end: 3}], hidden: true})).toMatchObject({status: "rejected", code: "lastVisibleAxisEntry"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
