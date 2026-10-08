import {expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "../index";

it("clears sparse content across preparation chunks and restores exact history", async () => {
  const sheetId = "sheet-1";
  let checkpoints = 0;
  const runtime = createWorkbookRuntime({rows: 512, cols: 2,
    preparationScheduler: async () => {checkpoints++;}}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId,
      writes: Array.from({length: 256}, (_, index) => ({row: index * 2, col: 0, input: String(index + 1)}))})).status).toBe("committed");
    const before = runtime.snapshot();
    checkpoints = 0;
    const result = await runtime.execute({kind: "cells.clearContent", sheetId,
      ranges: [{start: {row: 0, col: 0}, end: {row: 511, col: 0}}]});
    expect(result.status).toBe("committed");
    expect(checkpoints).toBeGreaterThan(0);
    for (let row = 0; row < 512; row++) expect(runtime.snapshot().cell(sheetId, {row, col: 0})).toBeUndefined();
    const cleared = runtime.snapshot().document();
    if (result.status !== "committed") throw new Error("Expected clear history");
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(cleared);
    expect(before.cell(sheetId, {row: 510, col: 0})?.value).toEqual({kind: "number", value: 256});
  } finally {runtime.dispose();}
});

it("retains unchanged blank validation targets across clear preparation pauses", async () => {
  let pause = false;
  const releases: (() => void)[] = [], sheetId = "sheet-1";
  const runtime = createWorkbookRuntime({rows: 512, cols: 2,
    preparationScheduler: () => pause ? new Promise<void>(resolve => releases.push(resolve)) : Promise.resolve()}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId,
      writes: Array.from({length: 256}, (_, row) => ({row, col: 0, input: "retained"}))})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 511, col: 0}, end: {row: 511, col: 0}}], allowBlank: false,
      invalidBehavior: "reject", condition: {kind: "boolean"},
    }})).status).toBe("committed");
    const before = runtime.snapshot();
    let publications = 0;
    runtime.subscribe(() => publications++);
    pause = true;
    const range = {start: {row: 0, col: 0}, end: {row: 511, col: 0}};
    const ticket = runtime.submit({kind: "cells.clearContent", sheetId, ranges: [range]});
    await vi.waitFor(() => expect(releases.length).toBeGreaterThan(0));
    expect(runtime.snapshot()).toBe(before);
    range.end.row = 255;
    let settled = false;
    void ticket.result.then(() => {settled = true;});
    await vi.waitFor(() => {
      for (const release of releases.splice(0)) release();
      expect(settled).toBe(true);
    }, {timeout: 5000, interval: 1});
    expect(await ticket.result).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
    expect(publications).toBe(0);
    expect(runtime.pendingCommandCount()).toBe(0);
  } finally {runtime.dispose(); for (const release of releases) release();}
});
