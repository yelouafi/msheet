import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime, importWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type WorkbookDocument} from "../index";
const options = {formulaFunctionPacks: [aggregates]}, sheetId = "sheet-1", tableId = "table-1";
const create = () => createWorkbookRuntime({rows: 8, cols: 8, ...options}, () => {});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot().document(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot().document();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before);
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), options, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after);}
  finally {loaded.runtime.dispose();}
}
function rejectDocument(document: WorkbookDocument) {
  expect(loadWorkbookRuntime(document, options, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  // Import checks identities before compiling or evaluating table formulas.
  const {results, ...authored} = document;
  expect(importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, options, () => {}))
    .toMatchObject({status: "rejected", code: "invalidDocument"});
}

it("rejects divergent table identities before loading and preflights valid surviving table formulas", async () => {
  const runtime = create(), ownerId = "sheet-2";
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "remove"}]});
    await commit(runtime, {kind: "cells.write", sheetId: ownerId, writes: [{row: 0, col: 0, input: "Owner"}]});
    await commit(runtime, {kind: "table.create", sheetId: ownerId, name: "OwnerTable", start: {row: 0, col: 0}, end: {row: 1, col: 0}});
    await commit(runtime, {kind: "table.setColumnFormula", tableId, columnId: runtime.snapshot().tables[tableId].columns[0].id,
      formula: "=SUM(Sheet1!A1:B3)", overridePolicy: "replace"});
    const before = runtime.snapshot(), document = JSON.parse(JSON.stringify(before.document()));
    expect(() => Object.assign(before.tables[tableId], {id: "divergent-internal-table-id"})).toThrow();
    document.tables[tableId].id = "divergent-internal-table-id";
    rejectDocument(document);
    expect(runtime.snapshot()).toBe(before);
    const listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    try {
      expect(await runtime.execute({kind: "range.shiftCells", sheetId, range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}},
        operation: "delete", axis: "row"})).toMatchObject({status: "rejected", message: expect.stringContaining("partially affect a formula reference range")});
      expect(runtime.snapshot()).toBe(before);
      expect(runtime.snapshot().document()).toEqual(before.document());
      expect(listener).not.toHaveBeenCalled();
    } finally {unsubscribe();}
  } finally {runtime.dispose();}
});

it("rejects duplicate column identities before loading but skips formulas in a legitimately removed column", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Removed"}, {row: 0, col: 1, input: "Survivor"}]});
    await commit(runtime, {kind: "table.create", sheetId, name: "DuplicateColumnPreflight", start: {row: 0, col: 0}, end: {row: 1, col: 1}});
    const [removed, survivor] = runtime.snapshot().tables[tableId].columns;
    await commit(runtime, {kind: "table.setColumnFormula", tableId, columnId: removed.id, formula: "=SUM(A1:B3)", overridePolicy: "replace"});
    const before = runtime.snapshot(), malformed = JSON.parse(JSON.stringify(before.document()));
    for (const column of malformed.tables[tableId].columns) column.id = "duplicate-column-id";
    expect(() => Object.assign(before.tables[tableId].columns[0], {id: survivor.id})).toThrow();
    rejectDocument(malformed);
    expect(runtime.snapshot()).toBe(before);
    await commit(runtime, {kind: "range.shiftCells", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}},
      operation: "delete", axis: "column"});
    expect(runtime.snapshot().tables[tableId].columns).toHaveLength(1);
    expect(runtime.snapshot().tables[tableId].columns[0].id).toBe(survivor.id);
    expect(runtime.snapshot().tables[tableId].columns[0].name).toBe("Survivor");
    expect(runtime.snapshot().tables[tableId].columns[0].calculatedFormula).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toBe("Survivor");
  } finally {runtime.dispose();}
});
