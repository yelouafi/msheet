import {expect, it} from "vitest";
import {copyCellContent} from "../features/copy-cell-content";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = (maxExpressionSteps: number) => createCalculationBudget(resolveCalculationLimits({maxExpressionSteps}));
const source = {row: 0, col: 0}, target = {row: 4, col: 4};
it("charges scans for literal text and reserves expansion only for real references", () => {
  const text = "A1".repeat(500), formula = `=A1&"${text}"`;
  expect(copyCellContent({kind: "formula", formula}, source, target, "Sheet1", budget(5000)))
    .toEqual({kind: "formula", formula: `=E5&"${text}"`});
  expect(() => copyCellContent({kind: "formula", formula}, source, target, "Sheet1", budget(100)))
    .toThrow(/maxExpressionSteps/);
  const dense = `=${Array(500).fill("A1").join("+")}`;
  expect(() => copyCellContent({kind: "formula", formula: dense}, source, target, "Sheet1", budget(7000)))
    .toThrow(/maxExpressionSteps/);
});
it("copies fifty thousand constant formulas within the existing command budget", () => {
  const shared = createCalculationBudget(resolveCalculationLimits());
  for (let row = 0; row < 50000; row++) {
    const content = {kind: "formula" as const, formula: `=${row}+2`};
    expect(copyCellContent(content, {row, col: 0}, {row, col: 1}, "Sheet1", shared)).toEqual(content);
  }
});
