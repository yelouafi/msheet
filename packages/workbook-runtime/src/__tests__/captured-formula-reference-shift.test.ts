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

it("uses worksheet reference space and the historical reference host, including non-anchor instances", () => {
  const shift = new CellShift("insert", "row", 10, 4, 1, 4, 4);
  const source = initial("=$E8"), before = JSON.stringify(source);
  const shifted = shiftCapturedFormulaBindingReferences([source], host, shift, budget());
  expect(shifted).toHaveLength(1);
  expect(readStructuralFormulaBinding(shifted[0], {row: 5, col: 3}, budget())).toBe("=$E11");
  expect(JSON.stringify(source)).toBe(before);
  const foreign = {...source, basis: {...source.basis, referenceHost: {id: "o", name: "Other"}}};
  const unchanged = shiftCapturedFormulaBindingReferences([foreign], host, shift, budget());
  expect(unchanged).toHaveLength(1);
  expect(readStructuralFormulaBinding(unchanged[0], {row: 5, col: 3}, budget())).toBe("=$E10");
  const changed = shiftCapturedFormulaBindingReferences([foreign], {id: "o", name: "Other"}, shift, budget());
  expect(changed).toHaveLength(1);
  expect(readStructuralFormulaBinding(changed[0], {row: 5, col: 3}, budget())).toBe("=$E11");
  const edge = shiftCapturedFormulaBindingReferences([initial("=$E1048574")], host, shift, budget());
  expect(edge).toHaveLength(1);
  expect(readStructuralFormulaBinding(edge[0], {row: 5, col: 3}, budget())).toBe("=#REF!");
  expect(() => shiftCapturedFormulaBindingReferences([initial()], host, shift, budget({maxCellReads: 1}))).toThrow(/Calculation limit/);
});

it("rejects forged detached modes, displacement, whole-axis operations and incompatible metadata", () => {
  const [captured] = shiftCapturedFormulaBindingReferences([{...initial(), transforms: [{kind: "translate", axis: "row", sourceStart: 3, destinationStart: 3}]}], host, new CellShift("insert", "row", 10, 4, 1, 4, 4), budget());
  for (const changes of [{relocate: true}, {relocate: 0}, {destinationStart: 4}, {lane: undefined}, {retainNameDonor: true}, {generatedRegions: []}]) {
    const input = {...captured, transforms: [captured.transforms[0], {...captured.transforms[1], ...changes}]};
    expect(() => decodeDocumentFormulaBinding(input, host.id, {rows: 10, cols: 10}, budget())).toThrow(/detached/);
  }
});

it("canonicalizes a captured whole lane through a host rename using the current capture host", () => {
  const renamed = {id: host.id, name: "Renamed"}, range = {start: {row: 0, col: 2}, end: {row: 1048575, col: 2}};
  const source: StructuralFormulaBinding = {range, basis: {formula: "=Data!C2>5", anchor: range.start, host, target: host}, transforms: [
    {kind: "renameSheet", sheetId: host.id, oldName: "Data", newName: "Renamed"},
  ]};
  const shifted = shiftCapturedFormulaBindingReferences([source], renamed, new CellShift("insert", "row", 100, 4, 1, 2, 2), budget(), undefined, renamed);
  expect(shifted).toEqual([
    {range: {start: {row: 0, col: 2}, end: {row: 2, col: 2}}, basis: {formula: "=Renamed!C2>5", anchor: {row: 0, col: 2}, host: renamed, target: renamed}, transforms: []},
    {range: {start: {row: 3, col: 2}, end: {row: 1048575, col: 2}}, basis: {formula: "=Renamed!C6>5", anchor: {row: 3, col: 2}, host: renamed, target: renamed}, transforms: []},
  ]);
});
