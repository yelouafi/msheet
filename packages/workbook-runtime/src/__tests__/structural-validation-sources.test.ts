import { expect, it } from "vitest";
import type { DataValidationRule } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralValidationSources } from "../features/structural-validation-sources";
import { validateDocumentValidationSources } from "../features/document-validation-sources";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const rule = (id: string, start: number, end: number): DataValidationRule => ({id, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
  allowBlank: false, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "range", sheetId: "source",
    range: {start: {row: start, col: 1}, end: {row: end, col: 1}}}}});

it("shrinks cross-sheet list sources without moving rule coverage or changing validation policy", () => {
  const current = ownData([rule("list", 0, 5)]);
  const result = prepareStructuralValidationSources(current, "source", "row", new AxisSplice("delete", 10, 1, 2), budget())!;
  expect(result[0].condition).toMatchObject({source: {range: {start: {row: 0, col: 1}, end: {row: 3, col: 1}}}});
  expect(result[0].ranges).toBe(current[0].ranges);
  expect(result[0]).toMatchObject({allowBlank: false, invalidBehavior: "reject"});
  expect(() => validateDocumentValidationSources(result, {source: {gridRows: 8, gridCols: 10}}, budget())).not.toThrow();
  expect(current[0].condition).toMatchObject({source: {range: {end: {row: 5}}}});
});

it("retains deleted source markers across subsequent insertions", () => {
  const current = ownData([rule("list", 1, 2)]);
  const result = prepareStructuralValidationSources(current, "source", "row", new AxisSplice("delete", 10, 1, 2), budget())!;
  expect(result[0].condition).toMatchObject({source: {broken: {code: "deletedRange"}}});
  expect(prepareStructuralValidationSources(result, "source", "row", new AxisSplice("insert", 8, 1, 2), budget())).toBe(result);
  expect(() => validateDocumentValidationSources(result, {}, budget())).not.toThrow();
  expect(current[0].condition).not.toMatchObject({source: {broken: {code: "deletedRange"}}});
});

it("shifts column references and preserves unrelated identity while bounding catalog work", () => {
  const current = ownData([rule("one", 0, 3), rule("two", 4, 5)]);
  const splice = new AxisSplice("insert", 10, 0, 1);
  const result = prepareStructuralValidationSources(current, "source", "col", splice, budget())!;
  expect(result[0].condition).toMatchObject({source: {range: {start: {col: 2}, end: {col: 2}}}});
  expect(prepareStructuralValidationSources(current, "other", "col", splice, budget())).toBe(current);
  for (const limits of [{maxCellReads: 1}, {maxMaterializedCells: 1}])
    expect(() => prepareStructuralValidationSources(current, "source", "col", splice, budget(limits))).toThrow("Calculation limit");
  expect(current[0].condition).toMatchObject({source: {range: {start: {col: 1}}}});
});
