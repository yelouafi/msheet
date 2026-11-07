import {expect, it, vi} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {readStoredCell} from "../internal/cell-store";
const id = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 1, col: 0}};
const copy = {kind: "range.copy" as const, sourceSheetId: id, sourceRange: range, targetSheetId: id, targetStart: {row: 1, col: 0}};
const write = (writes: {row: number; col: number; input: string}[]) => ({kind: "cells.write" as const, sheetId: id, writes});
const cell = (runtime: WorkbookRuntime, row: number, col = 0) => readStoredCell(runtime.read().state.document.sheets[id].cells, row, col);
it("gives copied borders new precedence and restores the allocator and neighboring owners through history", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.borders", sheetId: id, writes: [{row: 0, col: 0, side: "right", style: {color: "#ff0000"}}]});
  await runtime.execute({kind: "cells.borders", sheetId: id, writes: [{row: 5, col: 3, side: "left", style: {color: "#0000ff"}}]});
  const before = runtime.read().state, neighbor = before.document.sheets[id].borderEdges["v:3:5"].end;
  const copied = await runtime.execute({...copy, sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: {row: 5, col: 2}});
  if (copied.status !== "committed") throw new Error(`Expected border copy: ${copied.status}`);
  const after = runtime.read().state, edge = after.document.sheets[id].borderEdges["v:3:5"];
  expect(edge.end).toBe(neighbor);
  expect(edge.start!.style.color).toBe("#ff0000"); expect(edge.start!.order).toBeGreaterThan(edge.end!.order);
  expect(after.identities.nextBorderOrder).toBe(before.identities.nextBorderOrder + 1);
  await runtime.restore(copied.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(copied.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});
it("publishes overlapping rich copies once and restores exact history", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute(write([{row: 0, col: 0, input: "3"}, {row: 1, col: 0, input: "=A1*2"}]));
  await runtime.execute({kind: "cells.annotate", sheetId: id, writes: [{row: 0, col: 0, note: {author: "Ada", text: "copied"}}]});
  const before = runtime.read().state, listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
  const result = await runtime.execute(copy); unsubscribe();
  expect(result.status).toBe("committed"); expect(listener).toHaveBeenCalledTimes(1);
  expect(cell(runtime, 1)).toMatchObject({value: {note: {text: "copied"}, content: {value: {kind: "number", value: 3}}}});
  expect(cell(runtime, 2)).toMatchObject({value: {content: {formula: "=A2*2"}}});
  expect(readStoredCell(runtime.read().state.calculation.cells[id], 2, 0)).toMatchObject({value: {value: {kind: "number", value: 6}}});
  if (result.status !== "committed") throw new Error("Expected commit");
  const after = runtime.read().state;
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});
it("copies rule coverage and rejects validation added later in the same batch", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute(write([{row: 0, col: 0, input: "TRUE"}]));
  await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [range], allowBlank: true,
    invalidBehavior: "reject", condition: {kind: "boolean"}}});
  expect((await runtime.execute(copy)).status).toBe("committed");
  expect(runtime.read().state.document.sheets[id].dataValidationRules?.map(rule => rule.id)).toEqual(["rule-1", "rule-2"]);
  await runtime.execute(write([{row: 8, col: 0, input: "invalid"}]));
  const before = runtime.read();
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {...copy, sourceRange: {start: {row: 8, col: 0}, end: {row: 8, col: 0}}, targetStart: {row: 10, col: 0}},
    {kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: {row: 10, col: 0}, end: {row: 10, col: 0}}],
      allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}},
  ]})).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(runtime.read()).toBe(before);
});
it("copies spill anchors with regenerated children and rejects partial destination spills atomically", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute(write([{row: 0, col: 0, input: "=SEQUENCE(2)"}]));
  expect((await runtime.execute({...copy, targetStart: {row: 5, col: 0}})).status).toBe("committed");
  expect(readStoredCell(runtime.read().state.calculation.cells[id], 6, 0)).toMatchObject({value: {value: {kind: "number", value: 2}, spill: {kind: "child"}}});
  const before = runtime.read();
  expect((await runtime.execute({...copy, targetStart: {row: 6, col: 0}})).status).toBe("rejected");
  expect(runtime.read()).toBe(before);
});
it("uses original destination protection for rejection and blank-copy no-ops", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 0, col: 0, format: {locked: false}}, {row: 5, col: 0, format: {locked: false}}]});
  await runtime.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...defaults, formatCells: true}}});
  const before = runtime.read();
  expect(await runtime.execute({...copy, sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, targetStart: {row: 6, col: 0}})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect((await runtime.execute({...copy, sourceRange: {start: {row: 8, col: 0}, end: {row: 8, col: 0}}, targetStart: {row: 5, col: 0}})).status).toBe("unchanged");
  expect(runtime.read()).toBe(before);
  expect(runtime.snapshot().authoredFormat(id, {row: 5, col: 0})).toEqual({locked: false});
  expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(2);
});
