import { expect, it } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { prepareDocumentAuthoredCells } from "../features/document-authored-cells";
import { prepareDocumentCalculatedCells } from "../features/document-calculated-cells";
import { validateDocumentCellOwnership } from "../features/document-cell-ownership";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { CellRange } from "@msheet/core/types";

const limits = resolveCalculationLimits(), grid = {rows: 10, cols: 10};
function validate(authored: unknown, calculated: unknown, blockedSpillRanges: CellRange[] = []) {
  const budget = createCalculationBudget(limits);
  validateDocumentCellOwnership({authored: prepareDocumentAuthoredCells(authored, grid, budget),
    calculated: prepareDocumentCalculatedCells(calculated, grid, limits, budget), blockedSpillRanges}, budget);
}
const formula = {row: 0, col: 0, data: {content: {kind: "formula", formula: "={1,2}"}}};
const anchor = {row: 0, col: 0, data: {value: {kind: "number", value: 1}, spill: {kind: "anchor", height: 1, width: 2}}};
const child = {row: 0, col: 1, data: {value: {kind: "number", value: 2}, spill: {kind: "child", anchor: {row: 0, col: 0}}}};
const literal = (row: number, col: number, value: null | string) => ({row, col, data: {content: {kind: "literal", value, input: value ?? ""}, format: {bold: true}}});

it("accepts exported formula, literal and formatted spill-child ownership", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 1, format: {bold: true}}]});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "={1,2}"}, {row: 2, col: 0, input: "text"}, {row: 3, col: 0, input: "=1/0"},
  ]})).status).toBe("committed");
  const document = runtime.snapshot().document();
  expect(() => validate(document.sheets["sheet-1"].cells, document.results.cells["sheet-1"])).not.toThrow();
});

it.each([
  {name: "orphan scalar", authored: [], calculated: [{row: 0, col: 0, data: {value: null}}]},
  {name: "missing formula result", authored: [formula], calculated: []},
  {name: "literal mismatch", authored: [literal(0, 0, "old")], calculated: [{row: 0, col: 0, data: {value: "new"}}]},
  {name: "non-formula anchor", authored: [literal(0, 0, null)], calculated: [anchor, child]},
  {name: "spill over text", authored: [formula, literal(0, 1, "occupied")], calculated: [anchor, child]},
  {name: "spill over formula", authored: [formula, {...formula, col: 1}], calculated: [anchor, child]},
])("rejects contradictory result ownership: $name", ({authored, calculated}) => {
  expect(() => validate(authored, calculated)).toThrow(TypeError);
});

it("permits absent literal caches and blank authored metadata under spill children", () => {
  expect(() => validate([literal(1, 0, "text")], [])).not.toThrow();
  expect(() => validate([formula, literal(0, 1, null)], [anchor, child])).not.toThrow();
});

it("rejects spills intersecting root-supplied blockers and allows adjacent regions", () => {
  expect(() => validate([formula], [anchor, child], [{start: {row: 0, col: 1}, end: {row: 2, col: 2}}])).toThrow("overlaps");
  expect(() => validate([formula], [anchor, child], [{start: {row: 0, col: 2}, end: {row: 2, col: 3}}])).not.toThrow();
});
