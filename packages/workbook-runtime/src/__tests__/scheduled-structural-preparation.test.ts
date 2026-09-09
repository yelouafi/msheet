import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("can cancel relocation before formula evaluation and retry with exact references and history", async () => {
  let evaluations = 0;
  const formulaFunctionPacks = [{functions: [{id: "watch", canonicalName: "WATCH", category: "test",
    impl: () => {evaluations++; return {kind: "number" as const, value: 7};}}]}];
  const source = createWorkbookRuntime({rows: 600, cols: 5, formulaFunctionPacks}, () => {});
  expect((await source.execute({kind: "cells.write", sheetId: "sheet-1", writes:
    Array.from({length: 400}, (_, row) => [
      {row, col: 0, input: String(row)}, {row, col: 1, input: `=WATCH()+A${row + 1}`},
    ]).flat(),
  })).status).toBe("committed");
  let hold = true, paused = false, release = () => {};
  const loaded = loadWorkbookRuntime(source.snapshot().document(), {formulaFunctionPacks,
    preparationScheduler: () => {
      paused = true;
      return hold ? new Promise<void>(resolve => {release = resolve;}) : Promise.resolve();
    },
  }, () => {});
  source.dispose();
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    evaluations = 0;
    const before = runtime.snapshot();
    let publications = 0;
    runtime.subscribe(() => publications++);
    const command = {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1} as const;
    const ticket = runtime.submit(command);
    await vi.waitFor(() => expect(paused).toBe(true));
    expect(evaluations).toBe(0);
    expect(runtime.snapshot()).toBe(before);
    expect(publications).toBe(0);
    expect(ticket.cancel()).toBe(true);
    expect(await ticket.result).toMatchObject({status: "rejected", code: "canceled"});
    release();
    await Promise.resolve();
    expect(evaluations).toBe(0);
    expect(runtime.snapshot()).toBe(before);
    hold = false;
    const result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected commit");
    expect(publications).toBe(1);
    expect(runtime.snapshot().cell("sheet-1", {row: 400, col: 1})?.value).toEqual({kind: "number", value: 406});
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(after);
    const reloaded = loadWorkbookRuntime(after, {formulaFunctionPacks}, () => {});
    expect(reloaded.status).toBe("loaded");
    if (reloaded.status === "loaded") {
      expect(reloaded.runtime.snapshot().cell("sheet-1", {row: 400, col: 1})?.value).toEqual({kind: "number", value: 406});
      reloaded.runtime.dispose();
    }
  } finally {runtime.dispose();}
});
