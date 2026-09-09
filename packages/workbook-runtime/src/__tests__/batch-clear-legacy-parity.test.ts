import {expect, it, vi} from "vitest";
import * as calculation from "../features/calculation";
import * as language from "@msheet/formula-language";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("removes unformatted cells and rebuilds formulas once for a large clear", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    const coords = Array.from({length: 128}, (_, row) => ({row, col: 0}));
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: coords.map(coord => ({...coord, input: "Repeated value"}))})).status).toBe("committed");
    const before = runtime.snapshot().document();
    const plan = vi.spyOn(calculation, "planCalculation"), parse = vi.spyOn(language, "parse");
    let notifications = 0;
    const unsubscribe = runtime.subscribe(() => notifications++);
    let result;
    try {
      result = await runtime.execute({kind: "cells.clearContent", sheetId, ranges: coords.map(coord => ({start: coord, end: coord}))});
      expect(result.status).toBe("committed");
      expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
      // A single calculation plan replaces the legacy rebuild and per-cell sync API.
      expect(plan).toHaveBeenCalledTimes(1);
      expect(parse).not.toHaveBeenCalled();
      expect(notifications).toBe(1);
    } finally {unsubscribe(); plan.mockRestore(); parse.mockRestore();}
    if (result.status !== "committed") throw Error("Expected clear commit");
    const after = runtime.snapshot().document();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {try {expect(loaded.runtime.snapshot().document()).toEqual(after);} finally {loaded.runtime.dispose();}}
  } finally {runtime.dispose();}
});

it("retains formatting while clearing stored input", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    expect((await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Value"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]},
    ]})).status).toBe("committed");
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "cells.clearContent", sheetId, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
    expect(result.status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toEqual({input: "", value: null, format: {bold: true}});
    if (result.status !== "committed") throw Error("Expected clear commit");
    const after = runtime.snapshot().document();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
