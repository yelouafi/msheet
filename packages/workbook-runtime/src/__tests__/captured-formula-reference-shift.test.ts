import {expect, it} from "vitest";
import {shiftCapturedFormulaBindingReferences, extendCellShiftFormulaBindings} from "../features/cell-shift-formula-bindings";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {decodeDocumentFormulaBinding} from "../features/document-formula-binding";
import {CellShift} from "../internal/cell-shift";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {StructuralFormulaBinding} from "../model/rule-formula-binding";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const host = {id: "s", name: "Data"};
const range = {start: {row: 3, col: 3}, end: {row: 5, col: 5}};
const initial = (formula = "=$E$5+Other!$E$5"): StructuralFormulaBinding => ({range,
  basis: {formula, anchor: range.start, host, target: host}, transforms: []});

it.each(["row", "col"] as const)("keeps detached coverage fixed across %s displacement lanes and round trips", axis => {
  const shift = new CellShift("insert", axis, 10, 4, 1, 4, 4);
  const source = initial(), before = JSON.stringify(source);
  const [captured] = shiftCapturedFormulaBindingReferences([source], host, shift, budget());
  expect(captured.range).toEqual(range);
  expect(JSON.stringify(source)).toBe(before);
  const loaded = decodeDocumentFormulaBinding(JSON.parse(JSON.stringify(captured)), host.id, {rows: 10, cols: 10}, budget());
  expect(loaded).toEqual(captured);
  for (let row = 3; row <= 5; row++) for (let col = 3; col <= 5; col++)
    expect(readStructuralFormulaBinding(loaded, {row, col}, budget())).toBe(axis === "row" ? "=$E$6+Other!$E$5" : "=$F$5+Other!$E$5");
  const later = extendCellShiftFormulaBindings([loaded], host, shift, budget());
  const point = shift.mapCoordinate({row: 4, col: 4})!;
  const found = later.find(binding => point.row >= binding.range.start.row && point.row <= binding.range.end.row
    && point.col >= binding.range.start.col && point.col <= binding.range.end.col)!;
  expect(readStructuralFormulaBinding(found, point, budget())).toBe(axis === "row" ? "=$E$7+Other!$E$5" : "=$G$5+Other!$E$5");
});

it("checks reference overflow using the historical reference host, including non-anchor instances", () => {
  const shift = new CellShift("insert", "row", 10, 4, 1, 4, 4);
  const source = initial("=$E8"), before = JSON.stringify(source);
  expect(() => shiftCapturedFormulaBindingReferences([source], host, shift, budget())).toThrow(/boundary/);
  expect(JSON.stringify(source)).toBe(before);
  const foreign = {...source, basis: {...source.basis, referenceHost: {id: "o", name: "Other"}}};
  expect(shiftCapturedFormulaBindingReferences([foreign], host, shift, budget())).toHaveLength(1);
  expect(() => shiftCapturedFormulaBindingReferences([foreign], {id: "o", name: "Other"}, shift, budget())).toThrow(/boundary/);
  expect(() => shiftCapturedFormulaBindingReferences([initial()], host, shift, budget({maxCellReads: 1}))).toThrow(/Calculation limit/);
});

it("rejects forged detached modes, displacement, whole-axis operations and incompatible metadata", () => {
  const [captured] = shiftCapturedFormulaBindingReferences([initial()], host, new CellShift("insert", "row", 10, 4, 1, 4, 4), budget());
  for (const changes of [{relocate: true}, {relocate: 0}, {destinationStart: 4}, {lane: undefined}, {retainNameDonor: true}, {generatedRegions: []}]) {
    const input = {...captured, transforms: [{...captured.transforms[0], ...changes}]};
    expect(() => decodeDocumentFormulaBinding(input, host.id, {rows: 10, cols: 10}, budget())).toThrow(/detached/);
  }
});
