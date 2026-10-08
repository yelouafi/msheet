import {expect, it} from "vitest";
import {copyColumnWidths} from "../features/copy-column-widths";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const columns = (widths: Record<number, number>) => ({cols: 1000000, widths});
it("copies original widths across overlap and resets copied default widths", () => {
  const original = columns({0: 60, 2: 120, 3: 90, 8: 200});
  expect(copyColumnWidths(original, original, 0, 2, 1, budget())).toEqual({0: 60, 1: 60, 3: 120, 8: 200});
  expect(original.widths).toEqual({0: 60, 2: 120, 3: 90, 8: 200});
});
it("preserves destination identity when widths are already identical", () => {
  const destination = columns({8: 60});
  expect(copyColumnWidths(columns({0: 60}), destination, 0, 0, 8, budget())).toBe(destination.widths);
});
it("copies nearly a million default columns using only sparse overrides", () => {
  const source = columns({999998: 60}), destination = columns({999998: 80});
  expect(copyColumnWidths(source, destination, 0, 999998, 1,
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 2, maxMaterializedCells: 1})))).toEqual({999999: 60});
});
it("rejects invalid geometry, malformed overrides and exhausted work without mutation", () => {
  const source = columns({0: 60, 1: 90}), destination = columns({0: 100});
  expect(() => copyColumnWidths(source, destination, 0, 1, 999999, budget())).toThrow(/fit/);
  expect(() => copyColumnWidths(columns({0: NaN}), destination, 0, 1, 0, budget())).toThrow(/override/);
  expect(() => copyColumnWidths(source, destination, 0, 1, 0,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow(/limit/);
  expect(source.widths).toEqual({0: 60, 1: 90}); expect(destination.widths).toEqual({0: 100});
});
