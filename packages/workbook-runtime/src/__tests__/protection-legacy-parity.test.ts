import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1";

async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot().document(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot().document();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before);
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after);
}

it("persists worksheet and cell protection through a detached document boundary", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Input"}]});
    await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {locked: false, hiddenFormula: true}}]});
    const definition = {permissions: {...defaults, formatCells: true, insertRows: true}, editableRanges: [{
      name: "InputRange", ranges: [{start: {row: 0, col: 0}, end: {row: 3, col: 1}}], access: {kind: "open" as const},
    }]};
    await commit(runtime, {kind: "sheet.protect", sheetId, definition});
    const saved = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(saved.sheets[sheetId].protection).toEqual(definition);
    const loaded = loadWorkbookRuntime(saved, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      const restored = loaded.runtime;
      expect(restored.snapshot().document()).toEqual(saved);
      expect(restored.snapshot().sheet(sheetId).protection).toEqual(runtime.snapshot().sheet(sheetId).protection);
      expect(restored.snapshot().cell(sheetId, {row: 0, col: 0})).toMatchObject({
        value: "Input", format: {locked: false, hiddenFormula: true},
      });
      // The loaded policy must enforce access, not merely retain its metadata.
      const beforeDenied = restored.snapshot();
      expect(await restored.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 1, input: "Denied"}]}))
        .toMatchObject({status: "rejected", code: "worksheetProtected"});
      expect(restored.snapshot()).toBe(beforeDenied);
      await commit(restored, {kind: "cells.write", sheetId, writes: [{row: 3, col: 1, input: "Allowed"}]});
      await commit(restored, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Updated"}]});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("enforces structural protection and transforms editable ranges through permitted edits", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  const editableRanges = [{name: "Inputs", access: {kind: "open" as const}, ranges: [
    {start: {row: 2, col: 1}, end: {row: 5, col: 3}},
    {start: {row: 8, col: 6}, end: {row: 9, col: 7}},
  ]}];
  const splice = (axis: "row" | "column", operation: "insert" | "delete", index: number, count: number): WorkbookCommand =>
    ({kind: "sheet.spliceAxis", sheetId, axis, operation, index, count});
  const policy = () => runtime.snapshot().sheet(sheetId).protection;
  const authoredPolicy = () => {
    const source = policy()!;
    return {permissions: {...source.permissions}, editableRanges: source.editableRanges?.map(entry => ({
      ...entry, ranges: entry.ranges.map(range => ({start: {...range.start}, end: {...range.end}})),
    }))};
  };
  const permitted = {permissions: {...defaults, insertRows: true, deleteColumns: true, deleteRows: true}, editableRanges};
  try {
    await commit(runtime, {kind: "sheet.protect", sheetId, definition: {permissions: {...defaults}, editableRanges}});
    const before = runtime.snapshot();
    for (const command of [splice("row", "insert", 4, 2), splice("column", "delete", 1, 3), splice("row", "delete", 10, 2)]) {
      expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "worksheetProtected"});
      expect(runtime.snapshot()).toBe(before);
    }
    // Policy changes require explicit unprotection; structural commands never bypass it.
    await commit(runtime, {kind: "workbook.batch", commands: [
      {kind: "sheet.unprotect", sheetId}, {kind: "sheet.protect", sheetId, definition: permitted},
    ]});
    await commit(runtime, splice("row", "insert", 4, 2));
    expect(policy()?.editableRanges?.[0].ranges).toEqual([
      {start: {row: 2, col: 1}, end: {row: 7, col: 3}},
      {start: {row: 10, col: 6}, end: {row: 11, col: 7}},
    ]);
    // Deleting an axis also requires editable coverage across the entire band.
    const beforeColumnDelete = runtime.snapshot();
    expect(await runtime.execute(splice("column", "delete", 1, 3))).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(beforeColumnDelete);
    const current = authoredPolicy();
    await commit(runtime, {kind: "workbook.batch", commands: [
      {kind: "sheet.unprotect", sheetId},
      {kind: "cells.format", sheetId, writes: Array.from({length: 22}, (_, row) =>
        [1, 2, 3].map(col => ({row, col, format: {locked: false}}))).flat()},
      {kind: "sheet.protect", sheetId, definition: current},
    ]});
    await commit(runtime, splice("column", "delete", 1, 3));
    expect(policy()?.editableRanges?.[0].ranges).toEqual([
      {start: {row: 10, col: 3}, end: {row: 11, col: 4}},
    ]);
    const beforeRowDelete = runtime.snapshot();
    expect(await runtime.execute(splice("row", "delete", 10, 2))).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(beforeRowDelete);
    const shifted = authoredPolicy();
    await commit(runtime, {kind: "workbook.batch", commands: [
      {kind: "sheet.unprotect", sheetId},
      {kind: "cells.format", sheetId, writes: [10, 11].flatMap(row =>
        Array.from({length: 10}, (_, col) => ({row, col, format: {locked: false}})))},
      {kind: "sheet.protect", sheetId, definition: shifted},
    ]});
    await commit(runtime, splice("row", "delete", 10, 2));
    expect(policy()?.editableRanges).toEqual([]);
    expect(policy()?.permissions).toEqual(permitted.permissions);
    const saved = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(saved, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(saved);
      expect(await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Still locked"}]}))
        .toMatchObject({status: "rejected", code: "worksheetProtected"});
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
