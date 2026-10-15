import {describe, expect, it, vi} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {compareDocumentResultAgreement, countChangedFilterRows} from "../features/document-result-agreement";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {PackedGraphCodec} from "../internal/packed-graph";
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

  it("compares packed records privately with exact charges, field presence and spill diagnostics while preserving held reads", () => {
    const saved = new CellStoreBuilder<CalculatedCell>(new PackedCellCodec()), rebuilt = new CellStoreBuilder<CalculatedCell>(new PackedCellCodec());
    for (let row = 0; row < 64; row++) {
      saved.add(row, 0, row === 31 ? {value: num(row), spill: {kind: "anchor", height: 1, width: 2}}
        : row === 32 ? {value: {kind: "error", type: ErrorType.REF, message: undefined}} : {value: num(row)});
      if (row !== 63) rebuilt.add(row, 0, row === 32 ? {value: {kind: "error", type: ErrorType.REF}}
        : {value: num(row === 33 ? 999 : row)});
    }
    rebuilt.add(64, 0, {value: num(64)});
    function finish<T>(plan: Generator<void, T>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}
    const before = finish(saved.planFinish()), after = finish(rebuilt.planFinish()), held = readStoredCell(before, 31, 0);
    const read = PackedGraphCodec.prototype.read;
    const privateReads = vi.spyOn(PackedGraphCodec.prototype, "read").mockImplementation(function (this: PackedGraphCodec<unknown>, pack, slot, remember = true) {
      if (remember) throw Error("Private result agreement populated an observed graph cache.");
      return read.call(this, pack, slot, remember);
    });
    try {
      const exact = createCalculationBudget(resolveCalculationLimits({maxCellReads: 320}));
      expect(compareDocumentResultAgreement(before, after, exact, 3)).toEqual({changed: 5,
        samples: [{row: 31, col: 0}, {row: 32, col: 0}, {row: 33, col: 0}]});
      expect(exact.remaining("maxCellReads")).toBe(0);
      expect(() => compareDocumentResultAgreement(before, after, createCalculationBudget(resolveCalculationLimits({maxCellReads: 319})), 3)).toThrow("maxCellReads");
    } finally {privateReads.mockRestore();}
    const retained = readStoredCell(before, 31, 0);
    if (!held.present || !retained.present) throw Error("Missing held spill record");
    expect(retained.value).toBe(held.value);
    expect(held.value).toEqual({value: num(31), spill: {kind: "anchor", height: 1, width: 2}});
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

it.each([false, true])("compares complete irregular shapes with alias-value semantics (packed: %s)", packed => {
  const holes = new Array(2), explicit = [undefined, undefined], shared = {value: 7};
  const pairs: [unknown, unknown][] = [
    [{value: num(-0)}, {value: num(0)}],
    [{value: {kind: "error", type: ErrorType.REF}}, {value: {kind: "error", type: ErrorType.REF, message: undefined}}],
    [{value: null}, {value: null, spill: undefined}],
    [{value: {kind: "number", value: 2, extra: undefined}}, {value: num(2)}],
    [Object.assign([], {value: true}), {value: true}],
    [{value: Object.assign([], {kind: "number", value: 3})}, {value: num(3)}],
    [{value: "array", metadata: holes}, {value: "array", metadata: explicit}],
    [{value: "aliases", metadata: [shared, shared]}, {value: "aliases", metadata: [{value: 7}, {value: 7}]}],
    [{value: num(1), spill: {kind: "anchor", width: 2, height: 1}}, {value: num(1), spill: {kind: "anchor", width: 1, height: 2}}],
  ];
  const saved = new CellEditor<CalculatedCell>(null, packed ? new PackedCellCodec() : undefined), rebuilt = new CellEditor<CalculatedCell>(null, packed ? new PackedCellCodec() : undefined);
  for (const [index, [before, after]] of pairs.entries()) {saved.set(index, 0, before as CalculatedCell); rebuilt.set(index, 0, after as CalculatedCell);}
  expect(compareDocumentResultAgreement(saved.finish().cells, rebuilt.finish().cells, budget(), 3))
    .toEqual({changed: 8, samples: [{row: 0, col: 0}, {row: 1, col: 0}, {row: 2, col: 0}]});
});

it("keeps saved-first traversal and charges before field inspection or rebuilt-only checks", () => {
  const saved = store([[100, 0, {value: "saved"}], [0, 1, {value: "saved"}]]), rebuilt = store([[0, 0, {value: "new"}]]);
  const original = budget(), charges: number[] = [];
  const limited = {...original, charge: (name: Parameters<typeof original.charge>[0], amount: number) => {
    charges.push(amount); if (charges.length === 3) throw Error("resource first"); original.charge(name, amount);
  }};
  expect(() => compareDocumentResultAgreement(saved, rebuilt, limited, 1)).toThrow("resource first");
  expect(charges).toEqual([2, 2, 3]);
  expect(compareDocumentResultAgreement(saved, rebuilt, createCalculationBudget(resolveCalculationLimits({maxCellReads: 7})), 1))
    .toEqual({changed: 3, samples: [{row: 0, col: 0}]});
  for (const maxCellReads of [1, 3, 6]) expect(() => compareDocumentResultAgreement(saved, rebuilt,
    createCalculationBudget(resolveCalculationLimits({maxCellReads})), 1)).toThrow("maxCellReads");
});
