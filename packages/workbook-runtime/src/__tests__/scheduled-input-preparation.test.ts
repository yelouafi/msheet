import {expect, it, vi} from "vitest";
import * as language from "@msheet/formula-language";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("pauses input parsing before the next chunk and cancels without parsing or publishing its remainder", async () => {
  const releases: (() => void)[] = [];
  const runtime = createWorkbookRuntime({preparationScheduler: () => new Promise<void>(resolve => releases.push(resolve))}, () => {});
  const parse = vi.spyOn(language, "createCellDataFromInput");
  try {
    const before = runtime.snapshot();
    let publications = 0;
    runtime.subscribe(() => publications++);
    const ticket = runtime.submit({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 512}, (_, row) => ({row, col: 0, input: String(row)}))});
    await vi.waitFor(() => expect(releases).toHaveLength(1));
    expect(parse).toHaveBeenCalledTimes(128);
    expect(runtime.snapshot()).toBe(before);
    expect(publications).toBe(0);
    expect(ticket.cancel()).toBe(true);
    expect(await ticket.result).toMatchObject({status: "rejected", code: "canceled"});
    releases[0](); await Promise.resolve();
    expect(parse).toHaveBeenCalledTimes(128);
    expect(runtime.snapshot()).toBe(before);
    expect(publications).toBe(0);
    expect(runtime.pendingCommandCount()).toBe(0);
  } finally {parse.mockRestore(); runtime.dispose();}
});

it("owns pending inputs across parsing chunks and publishes a complete calculated document once", async () => {
  const releases: (() => void)[] = [];
  const runtime = createWorkbookRuntime({rows: 1, cols: 1, preparationScheduler: () => new Promise<void>(resolve => releases.push(resolve))}, () => {});
  try {
    const before = runtime.snapshot();
    let publications = 0;
    runtime.subscribe(() => publications++);
    const writes = Array.from({length: 256}, (_, row) => ({row, col: 0, input: row === 255 ? "=A1+1" : String(row + 1)}));
    const ticket = runtime.submit({kind: "cells.write", sheetId: "sheet-1", writes});
    await vi.waitFor(() => expect(releases).toHaveLength(1));
    expect(runtime.snapshot()).toBe(before);
    for (const write of writes) {write.row = 0; write.input = "hostile";}
    writes.length = 0;
    let settled = false;
    void ticket.result.then(() => {settled = true;});
    await vi.waitFor(() => {
      expect(publications).toBe(settled ? 1 : 0);
      for (const release of releases.splice(0)) release();
      expect(settled).toBe(true);
    }, {timeout: 5000, interval: 1});
    const result = await ticket.result;
    expect(result.status).toBe("committed");
    expect(publications).toBe(1);
    expect(runtime.snapshot().cell("sheet-1", {row: 128, col: 0})?.input).toBe("129");
    expect(runtime.snapshot().cell("sheet-1", {row: 255, col: 0})?.value).toEqual({kind: "number", value: 2});
    const after = runtime.snapshot().document();
    if (result.status !== "committed") throw Error("Expected commit");
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {try {expect(loaded.runtime.snapshot().document()).toEqual(after);} finally {loaded.runtime.dispose();}}
  } finally {runtime.dispose();}
});
