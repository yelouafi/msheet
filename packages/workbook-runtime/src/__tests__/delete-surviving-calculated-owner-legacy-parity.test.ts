import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it.each((["row", "column"] as const).flatMap(axis => [false, true].map(overridden => ({axis, overridden}))))("rejects partial $axis deletion for a surviving calculated owner (overridden: $overridden)", async ({axis, overridden}) => {
  const options = {rows: 8, cols: 8, formulaFunctionPacks: fullPreset}, runtime = createWorkbookRuntime(options, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");};
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: 3, col: 4, input: "Header"}]});
    await commit({kind: "table.create", sheetId, name: "Table1", start: {row: 3, col: 4}, end: {row: 4, col: 4}});
    const columnId = runtime.snapshot().tables["table-1"].columns[0].id;
    // The public command supplies the original metadata and its required
    // consistent follower. The override variant isolates the metadata owner.
    await commit({kind: "table.setColumnFormula", tableId: "table-1", columnId, formula: "=SUM(A1:B3)", overridePolicy: "replace"});
    if (overridden) await commit({kind: "cells.write", sheetId, writes: [{row: 4, col: 4, input: "manual"}]});
    expect(runtime.snapshot().tables["table-1"].columns[0].calculatedFormula).toBe("=SUM(A1:B3)");
    expect(runtime.snapshot().cellEditorInput(sheetId, {row: 4, col: 4})).toBe(overridden ? "manual" : "=SUM(A1:B3)");
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const target of [runtime, loaded.runtime]) {
        const before = target.snapshot(), document = before.document(), listener = vi.fn(), unsubscribe = target.subscribe(listener);
        try {
          expect(await target.execute({kind: "range.shiftCells", sheetId, operation: "delete", axis, range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}}))
            .toMatchObject({status: "rejected", code: "invalidCellShift"});
          expect(target.snapshot()).toBe(before); expect(target.snapshot().document()).toEqual(document); expect(listener).not.toHaveBeenCalled();
        } finally {unsubscribe();}
      }
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
