import { expect, it } from "vitest";
import type { DataValidationRule } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import {prepareStructuralValidationRules} from "../features/structural-validation-rules";
import {createFormulaEnvironment} from "../formula-environment";

import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const rule = (id: string, start: number, end: number): DataValidationRule => ({id, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
  allowBlank: false, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "reference", formula: `=Source!$B$${start + 1}:$B$${end + 1}`}, formulaAnchor: {row: 0, col: 0}}});

it("shrinks cross-sheet list sources without moving rule coverage or changing validation policy", () => {
  const current = ownData([rule("list", 0, 5)]);
  const result = prepareStructuralValidationRules(current, {id: "host", name: "Host"}, {id: "source", name: "Source"}, "row", new AxisSplice("delete", 10, 1, 2), budget(), undefined, createFormulaEnvironment([]))!;
  expect(result[0].condition).toMatchObject({source: {kind: "reference", formula: "=Source!$B$1:$B$4"}});
  expect(result[0].ranges).toEqual(current[0].ranges);
  expect(result[0]).toMatchObject({allowBlank: false, invalidBehavior: "reject"});
  expect(current[0].condition).toMatchObject({source: {formula: "=Source!$B$1:$B$6"}});
});

it("retains deleted source markers across subsequent insertions", () => {
  const current = ownData([rule("list", 1, 2)]);
  const result = prepareStructuralValidationRules(current, {id: "host", name: "Host"}, {id: "source", name: "Source"}, "row", new AxisSplice("delete", 10, 1, 2), budget(), undefined, createFormulaEnvironment([]))!;
  expect(result[0].condition).toMatchObject({source: {formula: "=#REF!"}});
  expect(prepareStructuralValidationRules(result, {id: "host", name: "Host"}, {id: "source", name: "Source"}, "row", new AxisSplice("insert", 8, 1, 2), budget(), undefined, createFormulaEnvironment([]))).toEqual(result);
  expect(current[0].condition).not.toMatchObject({source: {formula: "=#REF!"}});
});

it("shifts column references and preserves unrelated identity while bounding catalog work", () => {
  const current = ownData([rule("one", 0, 3), rule("two", 4, 5)]);
  const splice = new AxisSplice("insert", 10, 0, 1);
  const result = prepareStructuralValidationRules(current, {id: "host", name: "Host"}, {id: "source", name: "Source"}, "col", splice, budget(), undefined, createFormulaEnvironment([]))!;
  expect(result[0].condition).toMatchObject({source: {formula: "=Source!$C$1:$C$4"}});
  expect(prepareStructuralValidationRules(current, {id: "host", name: "Host"}, {id: "other", name: "Other"}, "col", splice, budget(), undefined, createFormulaEnvironment([]))).toEqual(current);
  for (const limits of [{maxCellReads: 1}, {maxMaterializedCells: 1}])
    expect(() => prepareStructuralValidationRules(current, {id: "host", name: "Host"}, {id: "source", name: "Source"}, "col", splice, budget(limits))).toThrow("Calculation limit");
  expect(current[0].condition).toMatchObject({source: {formula: "=Source!$B$1:$B$4"}});
});
