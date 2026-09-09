import {expect, it, vi} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {VersionStore} from "../internal/version-store";
import {ownData} from "../internal/owned-data";
import * as preparation from "../prepare-command";
import {createFormulaEnvironment} from "../formula-environment";
import type {WorkbookCommand} from "../index";

it("prepares one fresh delete candidate and publishes its exact sealed version", async () => {
  const runtime = new WorkbookRuntime({rows: 6, cols: 6}, () => {}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 1, col: 1, input: "remove"}, {row: 1, col: 2, input: "survive"},
    ]})).status).toBe("committed");
    const command: WorkbookCommand = {kind: "range.shiftCells", sheetId, operation: "delete", axis: "column",
      range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}};
    const before = runtime.read(), document = runtime.snapshot().document(), listener = vi.fn();
    const unsubscribe = runtime.subscribe(listener);
    const plan = vi.spyOn(preparation, "prepareWorkbookCommand"), seal = vi.spyOn(VersionStore.prototype, "prepare"), publish = vi.spyOn(VersionStore.prototype, "publish");
    try {
      // A detached semantic preflight has no publication authority. Submission
      // must prepare anew from the current version rather than reuse that result.
      const availability = preparation.prepareWorkbookCommand(before, ownData(command), createFormulaEnvironment([]));
      expect(availability.status).toBe("prepared");
      expect(runtime.read()).toBe(before);
      expect(seal).not.toHaveBeenCalled(); expect(publish).not.toHaveBeenCalled();
      plan.mockClear();
      const result = await runtime.execute(command);
      expect(result.status).toBe("committed");
      expect(plan).toHaveBeenCalledTimes(1);
      expect(plan.mock.calls[0][0]).toBe(before);
      const candidate = plan.mock.results[0].value as ReturnType<typeof preparation.prepareWorkbookCommand>;
      expect(candidate.status).toBe("prepared");
      expect(candidate).not.toBe(availability);
      if (candidate.status !== "prepared") throw Error(JSON.stringify(candidate));
      expect(seal).toHaveBeenCalledTimes(1);
      expect(seal.mock.calls[0][0]).toBe(before);
      expect(seal.mock.calls[0][1]).toBe(ownData(candidate.state));
      expect(publish).toHaveBeenCalledExactlyOnceWith(seal.mock.results[0].value);
      expect(runtime.read().state).toBe(ownData(candidate.state));
      expect(listener).toHaveBeenCalledTimes(1);
      expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toBe("survive");
      expect(runtime.snapshot().cell(sheetId, {row: 1, col: 2})).toBeUndefined();
      const after = runtime.snapshot().document();
      if (result.status !== "committed") throw Error(JSON.stringify(result));
      expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(document);
      expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
      expect(runtime.snapshot().document()).toEqual(after);
    } finally {plan.mockRestore(); seal.mockRestore(); publish.mockRestore(); unsubscribe();}
  } finally {runtime.dispose();}
});
