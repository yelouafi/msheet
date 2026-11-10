import { expect, it } from "vitest";
import { AxisSplice } from "../internal/axis-splice";
import { partitionStructuralFormulaAxis } from "../features/structural-formula-partitions";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const host = {id: "s", name: "Data"};
const input = {formula: "=A6", anchor: {row: 0, col: 0}, host, target: host, start: 0, end: 19};

it("partitions at both host displacement and relative-reference displacement changes", () => {
  expect(partitionStructuralFormulaAxis(input, "row", new AxisSplice("insert", 20, 5, 1), budget())).toEqual([0, 5, 20]);
  expect(partitionStructuralFormulaAxis(input, "row", new AxisSplice("delete", 20, 5, 1), budget())).toEqual([0, 1, 5, 6, 20]);
  expect(partitionStructuralFormulaAxis({...input, formula: "=A3+A7"}, "row", new AxisSplice("insert", 20, 5, 1), budget())).toEqual([0, 3, 5, 20]);
});

it("distinguishes absolute references, external hosts and endpoint orientation crossings", () => {
  const splice = new AxisSplice("insert", 20, 5, 1);
  const external = {...input, host: {id: "other", name: "Other"}};
  expect(partitionStructuralFormulaAxis({...external, formula: "=Data!$A$3"}, "row", splice, budget())).toEqual([0, 20]);
  expect(partitionStructuralFormulaAxis({...external, formula: "=Data!A3"}, "row", splice, budget())).toEqual([0, 3, 20]);
  expect(partitionStructuralFormulaAxis({...input, formula: "=SUM($A$4:A1)"}, "row", splice, budget())).toEqual([0, 3, 4, 5, 20]);
  expect(partitionStructuralFormulaAxis({...external, anchor: {row: 7, col: 0}, formula: "=Other!A1"}, "row", splice, budget())).toEqual([0, 7, 20]);
});

it("partitions large sparse coverage without enumerating cells and bounds syntax work", () => {
  const large = {...input, end: 500_000}, splice = new AxisSplice("insert", 500_001, 5, 1);
  expect(partitionStructuralFormulaAxis(large, "row", splice, budget({maxMaterializedCells: 3}))).toEqual([0, 5, 500_001]);
  expect(() => partitionStructuralFormulaAxis(large, "row", splice, budget({maxMaterializedCells: 2}))).toThrow("Calculation limit");
  expect(() => partitionStructuralFormulaAxis(large, "row", splice, budget({maxExpressionSteps: 1}))).toThrow("Calculation limit");
});

it("L4/L5 cuts before critical final-coordinate and insert-overflow transitions", () => {
  const whole = {...input, formula: "=C2>5", anchor: {row: 0, col: 2}, end: 1048575};
  expect(partitionStructuralFormulaAxis(whole, "row", new AxisSplice("delete", 1048576, 2, 1), budget()))
    .toEqual([0, 1, 2, 3, 1048574, 1048575, 1048576]);
  expect(partitionStructuralFormulaAxis(whole, "row", new AxisSplice("insert", 1048576, 0, 2), budget()))
    .toEqual([0, 1048573, 1048574, 1048575, 1048576]);
  // A donor copy translates only; splice and edge-pin transitions do not apply.
  expect(partitionStructuralFormulaAxis(whole, "row", new AxisSplice("insert", 1048576, 0, 2), budget(), true))
    .toEqual([0, 1048575, 1048576]);
});
