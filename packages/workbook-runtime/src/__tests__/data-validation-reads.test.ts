import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1", cell = {row: 0, col: 0};
const range = (row: number, col: number, endRow = row) => ({start: {row, col}, end: {row: endRow, col}});
it("resolves relative formula-name lists at the target coordinate and keeps old snapshots stable", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "0.25"}, {row: 1, col: 1, input: "Second"}]});
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {displayFormat: "0%"}}]});
  await runtime.execute({kind: "name.setFormula", name: "Choices", sheetId, baseCell: cell, refersTo: "=B1"});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0, 1)], allowBlank: true,
    invalidBehavior: "reject", condition: {kind: "list", source: {kind: "namedRange", name: "Choices"}}}});
  const before = runtime.snapshot(), read = before.dataValidation(sheetId, cell);
  expect(read?.list).toEqual({values: ["25%"]});
  expect(before.dataValidation(sheetId, {row: 1, col: 0})?.list).toEqual({values: ["Second"]});
  expect(Object.isFrozen(read?.list?.values)).toBe(true);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "Changed"}]});
  expect(before.dataValidation(sheetId, {row: 1, col: 0})?.list).toEqual({values: ["Second"]});
  expect(runtime.snapshot().dataValidation(sheetId, {row: 1, col: 0})?.list).toEqual({values: ["Changed"]});
  expect(before.dataValidation(sheetId, {row: 9, col: 0})).toBeNull();
  expect(() => before.dataValidation("__proto__", cell)).toThrow();
  expect(() => before.dataValidation(sheetId, {row: 10, col: 0})).toThrow();
});
it("uses retained name bindings after a cross-sheet move despite a shadowing target name", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  for (const [owner, input] of [[sheetId, "Original"], ["sheet-2", "Wrong"]]) {
    await runtime.execute({kind: "cells.write", sheetId: owner, writes: [{row: 0, col: 1, input}]});
    await runtime.execute({kind: "name.setRange", name: "Choices", sheetId: owner, start: {row: 0, col: 1}, scope: {kind: "worksheet", sheetId: owner}});
  }
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0)], allowBlank: true,
    invalidBehavior: "reject", condition: {kind: "list", source: {kind: "namedRange", name: "Choices"}}}});
  expect((await runtime.execute({kind: "range.move", sourceSheetId: sheetId, sourceRange: range(0, 0), targetSheetId: "sheet-2", targetStart: {row: 5, col: 2}})).status).toBe("committed");
  const moved = runtime.snapshot().dataValidation("sheet-2", {row: 5, col: 2});
  expect(moved?.list).toEqual({values: ["Original"]});
  expect(moved?.rule.formulaBindings?.length).toBeGreaterThan(0);
  const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.runtime.snapshot().dataValidation("sheet-2", {row: 5, col: 2})?.list).toEqual({values: ["Original"]});
});
it("reports unresolved sources and reserves the complete list before exposing values", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0)], allowBlank: true,
    invalidBehavior: "reject", condition: {kind: "list", source: {kind: "namedRange", name: "Missing"}}}});
  expect(runtime.snapshot().dataValidation(sheetId, cell)?.list).toEqual({values: [], error: "missingNamedRange"});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0)], allowBlank: true,
    invalidBehavior: "reject", condition: {kind: "list", source: {kind: "reference", formula: "=$B$1:$B$30"}, formulaAnchor: {row: 0, col: 0}}}});
  const limited = loadWorkbookRuntime(runtime.snapshot().document(), {calculationLimits: {maxMaterializedCells: 20}}, () => {});
  if (limited.status !== "loaded") throw new Error(limited.message);
  const before = limited.runtime.snapshot();
  expect(() => before.dataValidation(sheetId, cell)).toThrow("maxMaterializedCells");
  expect(limited.runtime.snapshot()).toBe(before);
});
