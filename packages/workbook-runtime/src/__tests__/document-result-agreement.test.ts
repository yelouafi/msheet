import {describe, expect, it} from "vitest";
import {compareDocumentResultAgreement, countChangedFilterRows} from "../features/document-result-agreement";
import {CellEditor} from "../internal/cell-store";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {CalculatedCell} from "../model/workbook";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const num = (value: number) => ({kind: "number" as const, value});
function store(entries: [number, number, CalculatedCell][]) {
  const editor = new CellEditor<CalculatedCell>(null);
  for (const [row, col, value] of entries) editor.set(row, col, value);
  return editor.finish().cells;
}

describe("comparing saved and recomputed cell results", () => {
  it("counts each differing address once: changed values, spill geometry, results the file lacks and orphans", () => {
    const saved = store([[0, 0, {value: num(1)}], [0, 1, {value: num(99)}], [0, 2, {value: num(3), spill: {kind: "anchor", height: 1, width: 2}}],
      [2, 1, {value: num(7)}], [5, 5, {value: null}]]);
    const rebuilt = store([[0, 0, {value: num(1)}], [0, 1, {value: num(2)}], [0, 2, {value: num(3)}], [1, 0, {value: num(4)}],
      [2, 0, {value: num(5)}], [2, 1, {value: num(6)}]]);
    const result = compareDocumentResultAgreement(saved, rebuilt, budget(), 10);
    // (0,1) value, (0,2) spill geometry, (1,0) result missing from the file, (2,0) literal cache missing from the file,
    // (2,1) wrong literal cache, (5,5) orphan. Only (0,0) agrees.
    expect(result.changed).toBe(6);
    expect(result.samples).toEqual([{row: 0, col: 1}, {row: 0, col: 2}, {row: 1, col: 0}, {row: 2, col: 0}, {row: 2, col: 1}, {row: 5, col: 5}]);
  });

  it("keeps only the first row-major samples when more addresses differ than the limit", () => {
    const rebuilt = store(Array.from({length: 7}, (_, index) => [6 - index, 6 - index, {value: num(index)}] as [number, number, CalculatedCell]));
    const result = compareDocumentResultAgreement(store([]), rebuilt, budget(), 3);
    expect(result.changed).toBe(7);
    expect(result.samples).toEqual([{row: 0, col: 0}, {row: 1, col: 1}, {row: 2, col: 2}]);
  });

  it("treats an absent result store as empty", () => {
    expect(compareDocumentResultAgreement(null, store([[0, 0, {value: num(1)}]]), budget(), 10)).toEqual({changed: 1, samples: [{row: 0, col: 0}]});
    expect(compareDocumentResultAgreement(null, null, budget(), 10)).toEqual({changed: 0, samples: []});
  });

  it("charges the shared budget while comparing", () => {
    const cells = store([[0, 0, {value: num(1)}]]);
    expect(() => compareDocumentResultAgreement(cells, cells, createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})), 10)).toThrow("Calculation limit");
  });
});

describe("comparing saved and recomputed filter visibility", () => {
  it("counts rows whose visibility differs in either direction", () => {
    expect(countChangedFilterRows({1: true, 2: true, 4: true}, {2: true, 3: true, 4: true}, budget())).toBe(2);
    expect(countChangedFilterRows({}, {7: true}, budget())).toBe(1);
    expect(countChangedFilterRows({7: true}, undefined, budget())).toBe(1);
    expect(countChangedFilterRows({3: true}, {3: true}, budget())).toBe(0);
    expect(countChangedFilterRows(undefined, undefined, budget())).toBe(0);
  });
});
