import {expect, it, vi} from "vitest";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";

it("preserves explicitly unaffected worksheet metadata when inserting a blank cell", async () => {
  const source = createWorkbookRuntime({rows: 5, cols: 5}, () => {}), sheetId = "sheet-1";
  let runtime: WorkbookRuntime | undefined;
  const commands: WorkbookCommand[] = [
    {kind: "sheet.create", name: "Second"},
    {kind: "sheet.setVisibility", sheetId, visibility: "hidden"},
    {kind: "sheet.setGridlines", sheetId, visible: false},
    {kind: "sheet.setTabColor", sheetId, color: "#123456"},
    {kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 1, size: 123}]},
    {kind: "sheet.setDimensions", sheetId, axis: "row", writes: [{index: 1, size: 31}]},
    {kind: "sheet.setPrintSettings", sheetId, settings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS, orientation: "landscape", manualRowBreaks: [4], repeatRows: {start: 3, end: 4}}},
    {kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}}},
  ];
  try {
    for (const command of commands) {const result = await source.execute(command); expect(result.status, JSON.stringify({command, result})).toBe("committed");}
    // Verifiers are host-owned document input; plain commands cannot install one.
    const input = JSON.parse(JSON.stringify(source.snapshot().document()));
    input.sheets[sheetId].protection.verifier = {kind: "legacy", hash: "ABCD"};
    const loaded = loadWorkbookRuntime(input, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    runtime = loaded.runtime;
    const before = runtime.snapshot(), document = before.document(), sheet = before.sheet(sheetId);
    const metadata = () => {
      const doc = runtime!.snapshot().document(), current = runtime!.snapshot().sheet(sheetId);
      return {settings: doc.settings, defaultGrid: doc.defaultGrid, sheetOrder: doc.sheetOrder,
        visibility: current.visibility, showGridlines: current.showGridlines, tabColor: current.tabColor,
        columnWidths: current.columnWidths, rowHeights: current.rowHeights, printSettings: current.printSettings,
        protection: current.protection, rows: current.rows, columns: current.columns};
    };
    const expected = metadata(), listener = vi.fn(); runtime.subscribe(listener);
    const query = {sheetId, axis: "row" as const, operation: "insert" as const, range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}};
    const available = await runtime.checkCellShift(query); expect(available, JSON.stringify(available)).toMatchObject({status: "available"});
    expect(runtime.snapshot()).toBe(before); expect(listener).not.toHaveBeenCalled();
    const result = await runtime.execute({kind: "range.shiftCells", ...query});
    expect(result.status, JSON.stringify(result)).toBe("committed"); if (result.status !== "committed") throw Error("Expected insertion");
    expect(metadata()).toEqual(expected); expect(runtime.snapshot().sheet(sheetId)).toEqual(sheet);
    expect(listener).toHaveBeenCalledTimes(1);
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(document);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const reloaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(reloaded.status).toBe("loaded"); if (reloaded.status !== "loaded") throw Error(reloaded.message);
    try {expect(reloaded.runtime.snapshot().document()).toEqual(after);} finally {reloaded.runtime.dispose();}
  } finally {runtime?.dispose(); source.dispose();}
});

it.each(["row", "column"] as const)("keeps protected local %s insertion distinct from cell edits and whole-axis permissions", async axis => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1";
  const start = {row: 1, col: 1}, destination = axis === "row" ? {row: 2, col: 1} : {row: 1, col: 2};
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{...start, input: "locked content"}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}})).status).toBe("committed");
    const before = runtime.snapshot(), protection = before.sheet(sheetId).protection;
    const query = {sheetId, axis, operation: "insert" as const, range: {start, end: start}};
    expect(await runtime.checkCellShift(query)).toMatchObject({status: "available"});
    expect(runtime.snapshot()).toBe(before);
    const inserted = await runtime.execute({kind: "range.shiftCells", ...query});
    expect(inserted.status).toBe("committed"); if (inserted.status !== "committed") throw Error("Expected insertion");
    const after = runtime.snapshot();
    expect(after.cell(sheetId, destination)?.input).toBe("locked content"); expect(after.cell(sheetId, start)).toBeUndefined();
    expect(after.sheet(sheetId).protection).toEqual(protection);
    expect(after.sheet(sheetId)).toMatchObject({rows: 8, columns: 8});
    for (const command of [
      {kind: "cells.write", sheetId, writes: [{...destination, input: "changed"}]},
      {kind: "range.shiftCells", ...query, operation: "delete"},
      {kind: "sheet.spliceAxis", sheetId, axis, operation: "insert", index: 1, count: 1},
    ] as const) {
      expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "worksheetProtected"});
      expect(runtime.snapshot()).toBe(after);
    }
    await runtime.restore(inserted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(inserted.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});
