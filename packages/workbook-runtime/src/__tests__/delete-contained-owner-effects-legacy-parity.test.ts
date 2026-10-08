import {expect, it, vi} from "vitest";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it("shrinks every contained range owner together when deleting the first of two cells", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {
    const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed"); return result;
  };
  const owned = {start: {row: 1, col: 1}, end: {row: 2, col: 1}}, projected = {start: {row: 1, col: 1}, end: {row: 1, col: 1}};
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "remove"}, {row: 2, col: 1, input: "survive"},
      {row: 0, col: 3, input: "=B2"}, {row: 1, col: 3, input: "=SUM(B2:B3)"}, {row: 2, col: 3, input: "link"}]});
    await commit({kind: "cells.annotate", sheetId, writes: [{row: 2, col: 3, hyperlink: {kind: "range", sheetId, range: owned}}]});
    await commit({kind: "name.setRange", name: "Owned", sheetId, ...owned});
    await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges: [owned], condition: {type: "formula", formula: "=SUM(B2:B3)>0"}, format: {bold: true}}});
    await commit({kind: "dataValidation.create", sheetId, definition: {ranges: [owned], condition: {kind: "list", source: {kind: "literal", values: ["survive"]}}, allowBlank: true, invalidBehavior: "reject"}});
    await commit({kind: "sheet.setPrintSettings", sheetId, settings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS, printArea: [owned]}});
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 0,
      anchor: {cell: {row: 5, col: 5}, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {type: "column", source: {kind: "range", sheetId, range: owned, orientation: "columns"}}}});
    const before = runtime.snapshot(), original = before.document(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    const result = await commit({kind: "range.shiftCells", sheetId, operation: "delete", axis: "row", range: projected});
    unsubscribe(); if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot(), deleted = after.document();
    expect(after.cellEditorInput(sheetId, {row: 1, col: 1})).toBe("survive");
    expect(after.cellEditorInput(sheetId, {row: 0, col: 3})).toBe("=#REF!");
    expect(after.cellEditorInput(sheetId, {row: 1, col: 3})).toBe("=SUM(B2:B2)");
    expect(after.cell(sheetId, {row: 2, col: 3})?.hyperlink).toMatchObject({kind: "range", range: projected});
    expect(Object.values(deleted.namedRanges).find(name => name.name === "Owned")).toMatchObject(projected);
    expect(after.sheet(sheetId).conditionalFormats![0].ranges).toEqual([projected]);
    // The surviving B3 rule owner originally evaluated B3:B4; its relative
    // formula becomes B2:B3 after moving up, unlike the fixed formula at D2.
    expect(after.sheet(sheetId).conditionalFormats![0].condition).toMatchObject({formula: "=SUM(B2:B3)>0"});
    expect(after.sheet(sheetId).dataValidationRules![0].ranges).toEqual([projected]);
    expect(after.sheet(sheetId).printSettings?.printArea).toEqual([projected]);
    expect(after.object("object-1")?.chart?.source).toMatchObject({kind: "range", range: projected});
    expect(listener).toHaveBeenCalledTimes(1); expect(after.revision).toBe(before.revision + 1);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(deleted);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(deleted);} finally {loaded.runtime.dispose();}
    expect(before.document()).toEqual(original); expect(after.document()).toEqual(deleted);
  } finally {runtime.dispose();}
});
