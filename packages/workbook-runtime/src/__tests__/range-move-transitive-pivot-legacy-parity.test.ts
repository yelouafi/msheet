import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {expect, it, vi} from "vitest";
import {PivotComputationError, synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1";
it.each([false, true])("settles a transitive Pivot source move atomically (executor failure: %s)", async fail => {
  let hold = false, release: (() => void) | undefined;
  const executor: PivotComputationExecutor = {execute(input, options) {
    const execution = synchronousPivotComputationExecutor.execute(input, options);
    if (!hold) return execution;
    const gate = new Promise<void>(resolve => {release = resolve;});
    return {...execution, result: Promise.all([execution.result, gate]).then(([output]) => {
      if (fail) throw new PivotComputationError("invalidDefinition", "Injected refresh failure");
      return output;
    })};
  }};
  const runtime = createWorkbookRuntime({rows: 24, cols: 12, formulaFunctionPacks: [aggregates], pivotComputationExecutor: executor}, () => {});
  const commit = async (command: WorkbookCommand) => {
    const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    return result.commit;
  };
  try {
    await commit({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Computed"},
      {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "=SUM(D1:E1)"},
      {row: 0, col: 3, input: "10"}, {row: 0, col: 4, input: "20"},
    ]});
    await commit({kind: "pivot.create", sheetId, name: "Report", anchor: {row: 12, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}},
        refreshPolicy: "onSourceChange", fieldIds: ["region", "computed"]},
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [],
        measures: [{id: "sum", caption: "Sum", sourceFieldId: "computed", summarizeBy: "sum"}]}});
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    try {
      hold = true;
      const pending = runtime.execute({kind: "range.move", sourceSheetId: sheetId, targetSheetId: sheetId,
        sourceRange: {start: {row: 0, col: 4}, end: {row: 0, col: 4}}, targetStart: {row: 0, col: 3}});
      await vi.waitFor(() => expect(release).toBeTypeOf("function"));
      expect(runtime.snapshot()).toBe(before); expect(notify).not.toHaveBeenCalled();
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.input).toBe("10");
      expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.input).toBe("20");
      expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 30});
      expect(runtime.snapshot().cell(sheetId, {row: 13, col: 1})?.value).toEqual({kind: "number", value: 30});
      hold = false; release!(); const result = await pending;
      if (fail) {
        expect(result).toMatchObject({status: "rejected", code: "invalidDefinition"});
        expect(runtime.snapshot()).toBe(before); expect(notify).not.toHaveBeenCalled();
      } else {
        expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result));
        const after = runtime.snapshot();
        expect(after.revision).toBe(before.revision + 1); expect(notify).toHaveBeenCalledExactlyOnceWith(result.commit);
        expect(after.cell(sheetId, {row: 0, col: 3})?.input).toBe("20");
        expect(after.cell(sheetId, {row: 0, col: 4})).toBeUndefined();
        // Excel 16.114 (2026-10-20): E1→D1 shrinks SUM(D1:E1) to SUM(D1:D1).
        // Retain the numeric transitive refresh contract; destination-only refs
        // separately regress to #REF! rather than binding the replacement data.
        expect(after.cell(sheetId, {row: 1, col: 1})?.input).toBe("=SUM(D1:D1)");
        expect(after.cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 20});
        expect(after.cell(sheetId, {row: 13, col: 1})?.value).toEqual({kind: "number", value: 20});
        expect(after.document().results.pivots["pivot-1"].sourceSnapshot.records).toEqual([{region: "East", computed: {kind: "number", value: 20}}]);
        const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {formulaFunctionPacks: [aggregates]}, () => {});
        expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
        try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
        expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
        expect(runtime.snapshot().document()).toEqual(before.document());
        expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
        expect(runtime.snapshot().document()).toEqual(after.document());
      }
    } finally {stop();}
  } finally {release?.(); runtime.dispose();}
});
