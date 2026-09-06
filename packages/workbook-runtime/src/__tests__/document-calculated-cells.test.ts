import { expect, it } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { prepareDocumentCalculatedCells } from "../features/document-calculated-cells";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { storedCells } from "../internal/cell-store";

const grid = {rows: 10, cols: 10};
function decode(input: unknown, options = {}) {
  const limits = resolveCalculationLimits(options);
  return prepareDocumentCalculatedCells(input, grid, limits, createCalculationBudget(limits));
}
const anchor = (height = 1, width = 2) => ({row: 0, col: 0, data: {value: {kind: "number", value: 1}, spill: {kind: "anchor", height, width}}});
const child = (row = 0, col = 1, anchorRow = 0, anchorCol = 0) => ({row, col, data: {value: null, spill: {kind: "child", anchor: {row: anchorRow, col: anchorCol}}}});

it("reconstructs exported spill/error results without changing their logical data", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "={1,2;3,4}"}, {row: 3, col: 0, input: "=1/0"},
  ]})).status).toBe("committed");
  const records = runtime.snapshot().document().results.cells["sheet-1"];
  const restored = decode(JSON.parse(JSON.stringify(records)));
  expect([...storedCells(restored)].map(([row, col, data]) => ({row, col, data}))).toEqual(records);
});

it.each([
  [anchor()], [child()], [anchor(), child(1, 0)], [anchor(), child(0, 1, 1, 1)],
  [anchor(0, 2)], [anchor(1.5, 2)], [anchor(1, 11)],
  [anchor(), {row: 0, col: 1, data: {value: null, spill: {kind: "anchor", height: 1, width: 1}}}],
  [{row: 0, col: 0, data: {value: 7}}],
  [{row: 0, col: 0, data: {value: null, spill: {kind: "invented"}}}],
  [{row: 0, col: 0, data: {value: null, spill: {kind: "child", anchor: {row: -1, col: 0}}}}],
].map(records => ({records})))("rejects malformed or incomplete spill topology: $records", ({records}) => {
  expect(() => decode(records)).toThrow(TypeError);
});

it("accepts unordered records but owns nested values and anchor coordinates", () => {
  const first = anchor(), second = child(), restored = decode([second, first]);
  second.data.spill.anchor.row = 5;
  first.data.value.value = 99;
  expect([...storedCells(restored)]).toMatchObject([[0, 0, {value: {value: 1}}], [0, 1, {spill: {anchor: {row: 0, col: 0}}}]]);
});

it("bounds arrays and validation work before returning a reconstructed store", () => {
  const records = [anchor(), child()];
  expect(() => decode(records, {maxArrayCells: 1})).toThrow("maxArrayCells");
  expect(() => decode(records, {maxCellReads: 3})).toThrow("maxCellReads");
  expect([...storedCells(decode(records))]).toHaveLength(2);
});
