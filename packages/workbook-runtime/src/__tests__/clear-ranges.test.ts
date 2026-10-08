import { expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime } from "../index";
const sheetId = "sheet-1";
const rect = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const covers = (ranges: readonly ReturnType<typeof rect>[], row: number, col: number) => ranges.some(r => row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col);

it.each(["cells.clearFormatting", "cells.clearAll"] as const)("%s clears the selected owners in one exact history entry", async kind => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "TRUE"}, {row: 2, col: 0, input: "TRUE"}]})).status).toBe("committed");
  await runtime.execute({kind: "cells.formatRanges", sheetId, ranges: [rect(0, 0, 2, 1)], format: {bold: true}});
  await runtime.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, note: {author: "A", text: "Note"}, hyperlink: {kind: "external", target: "https://example.com"}}]});
  await runtime.execute({kind: "cells.borderPreset", sheetId, ranges: [rect(0, 0, 2, 1)], preset: "all", style: {color: "#f00"}});
  await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {ranges: [rect(0, 0, 2, 1)], condition: {type: "formula", formula: "=A1"}, format: {italic: true}}});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [rect(0, 0, 2, 1)], allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}});
  const before = runtime.snapshot(), listener = vi.fn(), stop = runtime.subscribe(listener);
  const command = {kind, sheetId, ranges: [rect(1, 1, 0, 0), rect(0, 0)]};
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed"); expect(listener).toHaveBeenCalledTimes(1); stop();
  const after = runtime.snapshot(), cell = after.cell(sheetId, {row: 0, col: 0}), sheet = after.sheet(sheetId);
  if (kind === "cells.clearFormatting") expect(cell).toMatchObject({input: "TRUE", note: {text: "Note"}, hyperlink: {kind: "external"}});
  else expect(cell).toBeUndefined();
  expect(cell?.format).toBeUndefined();
  expect(after.cell(sheetId, {row: 2, col: 0})?.format?.bold).toBe(true);
  expect(sheet.borderEdges["h:0:0"]).toBeUndefined();
  expect(sheet.borderEdges["h:2:0"]).toMatchObject({end: {style: {color: "#ff0000"}}});
  expect(sheet.borderEdges["h:2:0"]?.start).toBeUndefined();
  for (let row = 0; row < 3; row++) {
    expect(covers(sheet.conditionalFormats![0].ranges, row, 0)).toBe(row === 2);
    expect(covers(sheet.dataValidationRules![0].ranges, row, 0)).toBe(kind === "cells.clearFormatting" || row === 2);
  }
  expect(loadWorkbookRuntime(after.document(), {}, () => {}).status).toBe("loaded");
  expect((await runtime.execute(command)).status).toBe("unchanged");
  if (result.status !== "committed") throw new Error("Expected clear");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
});

it.each(["cells.clearFormatting", "cells.clearAll"] as const)("%s rejects partial spills and handles the complete footprint", async kind => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=SEQUENCE(2,1)"}]});
  const blankChild = runtime.snapshot();
  expect((await runtime.execute({kind, sheetId, ranges: [rect(1, 0)]})).status).toBe("rejected"); expect(runtime.snapshot()).toBe(blankChild);
  await runtime.execute({kind: "cells.formatRanges", sheetId, ranges: [rect(0, 0, 1, 0)], format: {bold: true}});
  const before = runtime.snapshot();
  const outcome = await runtime.execute({kind, sheetId, ranges: [rect(0, 0, 1, 0)]});
  expect(outcome.status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.format).toBeUndefined();
  expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.spill?.kind).toBe(kind === "cells.clearFormatting" ? "child" : undefined);
  if (outcome.status === "committed") await runtime.restore(outcome.commit.history, "undo");
  expect(runtime.snapshot().document()).toEqual(before.document());
});

it("rejects protected clears and rolls back an earlier content change when metadata is denied", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "keep"}]});
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {locked: false, bold: true}}]});
  await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: false}}});
  const before = runtime.snapshot(), listener = vi.fn(); runtime.subscribe(listener);
  for (const kind of ["cells.clearFormatting", "cells.clearAll"] as const) {
    expect(await runtime.execute({kind, sheetId, ranges: [rect(0, 0)]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  }
  expect(listener).not.toHaveBeenCalled();
});

it("preserves structural validation bindings when Clear All removes their original coverage", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 15, col: 1, input: "8"}, {row: 16, col: 1, input: "0"}]});
  expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [rect(0, 0, 14, 0)],
    condition: {kind: "customFormula", formula: "=B6>3", formulaAnchor: {row: 0, col: 0}}, allowBlank: false, invalidBehavior: "reject"}})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 5, count: 1})).status).toBe("committed");
  const before = runtime.snapshot();
  expect(before.document().sheets[sheetId].dataValidationRules![0].formulaBindings).toHaveLength(1);
  expect((await runtime.execute({kind: "cells.clearAll", sheetId, ranges: [rect(0, 0, 10, 0)]})).status).toBe("committed");
  const after = runtime.snapshot();
  const loaded = loadWorkbookRuntime(after.document(), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error("Expected reload");
  for (const current of [runtime, loaded.runtime]) {
    expect((await current.execute({kind: "cells.write", sheetId, writes: [{row: 11, col: 0, input: "1"}]})).status).toBe("committed");
    expect(await current.execute({kind: "cells.write", sheetId, writes: [{row: 12, col: 0, input: "1"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
  }
  expect(before.document().sheets[sheetId].dataValidationRules![0].ranges[0].start.row).toBe(0);
});

it("keeps table headers consistent after Clear All and round-trips the resulting document", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "5"}]});
  expect((await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 0}, name: "Sales"})).status).toBe("committed");
  await runtime.execute({kind: "cells.formatRanges", sheetId, ranges: [rect(0, 0, 2, 0)], format: {bold: true}});
  expect((await runtime.execute({kind: "cells.clearAll", sheetId, ranges: [rect(0, 0, 2, 0)]})).status).toBe("committed");
  const snapshot = runtime.snapshot(), table = Object.values(snapshot.tables)[0];
  expect(snapshot.cell(sheetId, {row: 0, col: 0})?.input).toBe(table.columns[0].name);
  expect(snapshot.cell(sheetId, {row: 1, col: 0})?.input ?? "").toBe("");
  expect(loadWorkbookRuntime(snapshot.document(), {}, () => {}).status).toBe("loaded");
});

it("cannot erase protection settings through Clear Formatting when formatting is permitted", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {hiddenFormula: true, bold: true}}]});
  await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, formatCells: true}}});
  const before = runtime.snapshot();
  expect(await runtime.execute({kind: "cells.clearFormatting", sheetId, ranges: [rect(0, 0)]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(before);
});
