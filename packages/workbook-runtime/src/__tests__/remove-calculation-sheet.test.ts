import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { removeCalculationSheet } from "../remove-calculation-sheet";
import { intersectingReads } from "../internal/read-index";

it("removes deleted formula owners but preserves surviving read-target indexes", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.create", name: "Data"},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "4"}]},
    {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "=Sheet1!B1+1"}]},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=Data!A1+1"}]},
  ]});
  const before = runtime.read();
  const removed = removeCalculationSheet(before.state.calculation, "sheet-1", []);
  for (const store of [removed.cells, removed.programs, removed.dependencies, removed.volatileFormulas, removed.spillAnchors, removed.filteredRows]) {
    expect(Object.hasOwn(store, "sheet-1")).toBe(false);
  }
  expect(removed.readIndex.DATA).toBeUndefined();
  expect([...intersectingReads(removed.readIndex.SHEET1, {sheet: "SHEET1", top: 0, bottom: 0, left: 1, right: 1})].map(read => read.owner.sheetId)).toEqual(["sheet-2"]);
  expect(removed.cells["sheet-2"]).toBe(before.state.calculation.cells["sheet-2"]);
  expect(before.state.calculation.readIndex.DATA).not.toBeNull();
  expect(runtime.read()).toBe(before);
});
