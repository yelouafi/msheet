import {expect, it} from "vitest";
import {renameStructuralFormulaBindingWorkbook, readStructuralFormulaBinding, type StructuralFormulaBinding} from "../features/structural-formula-bindings";
import {decodeDocumentFormulaBinding} from "../features/document-formula-binding";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const host = {id: "sheet-1", name: "Sheet1"};
const binding: StructuralFormulaBinding = {range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}},
  basis: {formula: "=Book1!Rate+Book1!Missing+Book1!A1", anchor: {row: 0, col: 0}, host, target: host}, transforms: []};

it("owns captured workbook-name membership across rename replay and detached loading", () => {
  const names = ["RATE"];
  const [renamed] = renameStructuralFormulaBindingWorkbook([binding], "Book1", "Book2", budget(), names);
  names[0] = "MISSING";
  const loaded = decodeDocumentFormulaBinding(JSON.parse(JSON.stringify(renamed)), host.id, {rows: 20, cols: 10}, budget());
  expect(loaded).toEqual(renamed);
  expect(readStructuralFormulaBinding(loaded, {row: 1, col: 0}, budget())).toBe("=Book2!Rate+Book1!Missing+Book1!A2");
  const [again] = renameStructuralFormulaBindingWorkbook([loaded], "Book2", "Book3", budget(), ["RATE", "MISSING"]);
  expect(readStructuralFormulaBinding(again, {row: 2, col: 0}, budget())).toBe("=Book3!Rate+Book1!Missing+Book1!A3");
  expect(binding.transforms).toEqual([]);
});

it("retains replay semantics of older unfiltered workbook rename programs", () => {
  const [old] = renameStructuralFormulaBindingWorkbook([binding], "Book1", "Book2", budget());
  const loaded = decodeDocumentFormulaBinding(JSON.parse(JSON.stringify(old)), host.id, {rows: 20, cols: 10}, budget());
  expect(readStructuralFormulaBinding(loaded, {row: 0, col: 0}, budget())).toBe("=Book2!Rate+Book2!Missing+Book1!A1");
});

it.each([[null], ["rate"], [""], [" RATE "]])("rejects malformed captured name keys %j", value => {
  const input = {...binding, transforms: [{kind: "renameWorkbook", oldName: "Book1", newName: "Book2", nameKeys: [value]}]};
  expect(() => decodeDocumentFormulaBinding(input, host.id, {rows: 20, cols: 10}, budget())).toThrow("captured workbook name");
});
