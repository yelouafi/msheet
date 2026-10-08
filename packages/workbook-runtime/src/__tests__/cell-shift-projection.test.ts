import { expect, it } from "vitest";
import { CellShift } from "../internal/cell-shift";
import { rewriteCellShiftFormulaReferences } from "../features/cell-shift-formula-references";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

it("matches enumerated surviving coverage for both axes, directions and every small-grid lane intersection", () => {
  // Independent finite-grid oracle: enumerate surviving axis coordinates.
  // Compatibility preserves the original orthogonal span, even if a lane vanishes.
  for (const axis of ["row", "col"] as const) for (const kind of ["insert", "delete"] as const)
    for (let index = 0; index < 5; index++) for (let count = 1; count <= 5 - index; count++) {
      const shift = new CellShift(kind, axis, 5, index, count, 1, 2);
      const coord = (a: number, b: number) => axis === "row" ? {row: a, col: b} : {row: b, col: a};
      for (let first = 0; first < 7; first++) for (let last = first; last < 7; last++)
        for (let left = 0; left < 4; left++) for (let right = left; right < 4; right++) {
          const surviving: {row: number; col: number}[] = [];
          for (let a = first; a <= last; a++) for (let b = left; b <= right; b++) {
            let mapped: number | null = a;
            if (b >= 1 && b <= 2 && a >= index) {
              if (kind === "insert") mapped = a + count < 5 ? a + count : null;
              else mapped = a < index + count ? null : a - count;
            }
            const next = mapped === null ? null : coord(mapped, b);
            expect(shift.mapCoordinate(coord(a, b))).toEqual(next);
            if (next) surviving.push(next);
          }
          const values = surviving.map(c => c[axis]);
          const low = Math.min(...values), high = Math.max(...values);
          const expected = surviving.length ? {start: coord(low, left), end: coord(high, right)} : null;
          expect(shift.mapRange({start: coord(first, left), end: coord(last, right)})).toEqual(expected);
          expect(shift.mapRange({start: coord(last, right), end: coord(first, left)}))
            .toEqual(expected ? {start: coord(first === last ? low : high, right), end: coord(first === last ? high : low, left)} : null);
        }
    }
});

it("projects billion-cell coverage without materializing its members", () => {
  const shift = new CellShift("insert", "row", 1_000_000_000, 5, 10, 1, 2);
  expect(shift.mapRange({start: {row: 0, col: 1}, end: {row: 999_999_999, col: 2}}))
    .toEqual({start: {row: 0, col: 1}, end: {row: 999_999_999, col: 2}});
  expect(shift.mapCoordinate({row: 999_999_999, col: 1})).toBeNull();
  expect(new CellShift("delete", "row", 5, 0, 5, 0, 0).mapRange({start: {row: 0, col: 0}, end: {row: 4, col: 0}})).toBeNull();
});

it("rejects malformed geometry and identifies partially affected rectangular owners", () => {
  expect(() => new CellShift("insert", "row", 5, 4, 2, 0, 0)).toThrow();
  expect(() => new CellShift("delete", "col", 5, 0, 1, 2, 1)).toThrow();
  const shift = new CellShift("delete", "row", 5, 2, 1, 1, 2);
  expect(shift.laneRelation({start: {row: 2, col: 0}, end: {row: 4, col: 1}})).toBe("partial");
  expect(shift.affects({start: {row: 0, col: 0}, end: {row: 1, col: 2}})).toBe(false);
  expect(shift.affects({start: {row: 2, col: 1}, end: {row: 4, col: 2}})).toBe(true);
  expect(() => shift.mapCoordinate({row: -1, col: 2})).toThrow();
  expect(Object.isFrozen(shift)).toBe(true);
});

it("rewrites lane references, preserves qualifiers and absolutes, and bounds parsing work", () => {
  const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
  const shift = new CellShift("delete", "row", 10, 1, 2, 1, 1);
  const rewrite = (formula: string) => rewriteCellShiftFormulaReferences(formula, "Data", "Data", shift, budget());
  expect(rewrite('=$B$2+A2+Other!B2+"B2"+SUM(B1:B5)+SUM(A1:B5)'))
    .toBe('=#REF!+A2+Other!B2+"B2"+SUM(B1:B3)+SUM(A1:B5)');
  expect(rewrite("=SUM('Data'!$B$5:'DATA'!B1)")).toBe("=SUM('Data'!$B$3:'DATA'!B1)");
  expect(rewriteCellShiftFormulaReferences("=Data!B4+B4", "Other", "Data", shift, budget())).toBe("=Data!B2+B4");
  expect(() => rewriteCellShiftFormulaReferences("=B4+B5", "Data", "Data", shift, budget({maxDependencyEdges: 1}))).toThrow("Calculation limit");
  expect(() => rewriteCellShiftFormulaReferences("=B4", "Data", "Data", shift, budget({maxExpressionSteps: 1}))).toThrow("Calculation limit");
});
