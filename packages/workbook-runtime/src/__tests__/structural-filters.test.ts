import { expect, it } from "vitest";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import type { AuthoredRangeFilter } from "../model/workbook";
import { prepareStructuralFilters } from "../features/structural-filters";
import { decodeDocumentFilters } from "../features/document-filters";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const filters = () => ownData<Record<string, AuthoredRangeFilter>>({f: {range: {start: {row: 1, col: 1}, end: {row: 5, col: 4}},
  hasHeaders: true, hasTotals: true, hiddenRows: {}, criteria: {1: {type: "blank"}, 3: {type: "equals", value: "Yes"}}, sort: {kind: "value", col: 3, order: "asc"}}});

it("projects criteria and sort ownership by absolute columns and removes deleted criteria", () => {
  const current = filters();
  const result = prepareStructuralFilters(current, "col", new AxisSplice("delete", 10, 2, 2), budget())!;
  expect(result.f).toEqual({range: {start: {row: 1, col: 1}, end: {row: 5, col: 2}}, hasHeaders: true, hasTotals: true, hiddenRows: {}, criteria: {1: {type: "blank"}}});
  expect(decodeDocumentFilters(result, {rows: 10, cols: 10}, budget())).toEqual(result);
  expect(result.f.criteria[1]).toBe(current.f.criteria[1]);
  const inserted = prepareStructuralFilters(current, "col", new AxisSplice("insert", 10, 2, 2), budget())!;
  expect(inserted.f).toMatchObject({range: {end: {col: 6}}, criteria: {5: {type: "equals", value: "Yes"}}, sort: {col: 5}});
  expect(prepareStructuralFilters(inserted, "col", new AxisSplice("delete", 10, 2, 2), budget())).toEqual(current);
});

it("does not promote data rows when headers or totals are deleted and removes empty filters", () => {
  const current = filters();
  expect(prepareStructuralFilters(current, "row", new AxisSplice("delete", 10, 1, 1), budget())?.f).toMatchObject({hasHeaders: false, hasTotals: true});
  expect(prepareStructuralFilters(current, "row", new AxisSplice("delete", 10, 5, 1), budget())?.f).toMatchObject({hasHeaders: true, hasTotals: false});
  expect(prepareStructuralFilters(current, "row", new AxisSplice("delete", 10, 1, 5), budget())).toEqual({});
  expect(current.f.hasHeaders).toBe(true);
});

it("preserves no-op identity and rejects budget exhaustion without changing source filters", () => {
  const current = filters();
  expect(prepareStructuralFilters(current, "row", new AxisSplice("insert", 10, 9, 1), budget())).toBe(current);
  expect(() => prepareStructuralFilters(current, "col", new AxisSplice("insert", 10, 0, 1), budget({maxCellReads: 1}))).toThrow("Calculation limit");
  expect(current.f.sort?.col).toBe(3);
});
