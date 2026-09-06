import { expect, it } from "vitest";
import { createWorkbookRuntime } from "../index";
import { readVisibleRanges } from "../read-visible-ranges";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 5, col: 5}};
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));

it("matches cellwise visibility for overlapping masks and collapsed outlines", () => {
  for (let seed = 0; seed < 64; seed++) {
    const hiddenRows = Object.fromEntries(Array.from({length: 6}, (_, i) => [i, !!(seed & 1 << i)]));
    const filteredRows = {2: true}, hiddenColumns = {1: true, 4: true};
    const rowGroups = [{id: "outer", start: 2, end: 4, collapsed: seed % 2 === 0}, {id: "inner", start: 3, end: 3, collapsed: true}];
    const found = readVisibleRanges({hiddenRows, filteredRows, hiddenColumns, rowGroups}, [range], budget());
    for (let row = 0; row < 6; row++) for (let col = 0; col < 6; col++) {
      const count = found.filter(r => row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col).length;
      const visible = !hiddenRows[row] && row !== 2 && col !== 1 && col !== 4 && row !== 3 && !(seed % 2 === 0 && row === 4);
      expect(count).toBe(visible ? 1 : 0);
    }
  }
});

it("reads settled filters and retained snapshots and validates all range inputs", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Header"}, {row: 1, col: 0, input: "1"}, {row: 2, col: 0, input: "2"},
  ]});
  const before = runtime.snapshot(), area = {start: {row: 0, col: 0}, end: {row: 2, col: 2}};
  expect((await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId}, range: area,
    criteria: {0: {type: "oneOf", values: [2]}}})).status).toBe("committed");
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: true}]});
  await runtime.execute({kind: "outline.create", sheetId, axis: "row", start: 2, end: 2, collapsed: true});
  const result = runtime.snapshot().visibleRanges(sheetId, [area]);
  expect(result).toEqual([{start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 0, col: 2}, end: {row: 0, col: 2}}]);
  expect(before.visibleRanges(sheetId, [area])).toEqual([area]);
  expect(Object.isFrozen(result[0].start)).toBe(true);
  expect(() => before.visibleRanges(sheetId, [{...area, sheet: "foreign"}])).toThrow("local");
  expect(() => before.visibleRanges(sheetId, [{...area, end: {row: 10, col: 0}}])).toThrow("outside");
  expect(() => before.visibleRanges("missing", [])).toThrow("does not exist");
});

it("handles large and reversed disjoint ranges with bounded output allocation", () => {
  const area = {start: {row: 999999, col: 9999}, end: {row: 0, col: 0}};
  expect(readVisibleRanges({}, [area], budget({maxExpressionSteps: 2, maxMaterializedCells: 3})))
    .toEqual([{start: area.end, end: area.start}]);
  expect(() => readVisibleRanges({hiddenRows: {1: true}, hiddenColumns: {1: true}}, [range], budget({maxMaterializedCells: 8})))
    .toThrow("maxMaterializedCells");
  expect(readVisibleRanges({}, [range, {start: {row: 8, col: 8}, end: {row: 9, col: 9}}], budget())).toHaveLength(2);
});
