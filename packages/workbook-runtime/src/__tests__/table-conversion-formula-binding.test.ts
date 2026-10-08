import {expect, it, vi} from "vitest";
import {ownData} from "../internal/owned-data";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {StructuralFormulaBinding, TableRangeConversion} from "../model/rule-formula-binding";
import {transformFormulaBindingReferences} from "../features/formula-binding-reference-transform";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {decodeDocumentFormulaBinding} from "../features/document-formula-binding";
import {decodeTableRangeConversion} from "../features/table-range-conversion-binding";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const conversion: TableRangeConversion = {
  kind: "convertTableToRange", sheetName: "Data",
  table: {id: "t", sheetId: "s", name: "Sales", hasHeaders: true,
    range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
    columns: [{id: "a", name: "Amount", index: 0}, {id: "b", name: "Result", index: 1}]},
};
const binding = ownData<StructuralFormulaBinding>({range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}},
  basis: {formula: "=[@Amount]+SUM(Sales[Amount])", anchor: {row: 1, col: 1}, host: {id: "s", name: "Data"}, target: {id: "s", name: "Data"}}, transforms: []});

it("replays converted table geometry per caller after native decoding and later sheet rename", () => {
  const input = {...conversion};
  const [converted] = transformFormulaBindingReferences([binding], input, budget());
  input.sheetName = "Unrelated";
  expect(binding.transforms).toEqual([]);
  const [renamed] = transformFormulaBindingReferences([converted], {kind: "renameSheet", sheetId: "s", oldName: "Data", newName: "New Data"}, budget());
  const decoded = decodeDocumentFormulaBinding(JSON.parse(JSON.stringify(renamed)), "s", {rows: 20, cols: 12}, budget());
  expect(decoded).toEqual(renamed);
  for (const row of [1, 2]) expect(readStructuralFormulaBinding(decoded, {row, col: 1}, budget()))
    .toBe(`='New Data'!$A${row + 1}+SUM('New Data'!$A$2:$A$3)`);
});

it("does not capture another table's implicit references while converting explicit references", () => {
  const other = ownData({...binding, basis: {...binding.basis, host: {id: "other", name: "Other"}, target: {id: "other", name: "Other"}}});
  const [converted] = transformFormulaBindingReferences([other], conversion, budget());
  expect(readStructuralFormulaBinding(converted, {row: 1, col: 1}, budget())).toBe("=[@Amount]+SUM(Data!$A$2:$A$3)");
});

it("rejects malformed historical schemas, accessors and exhausted conversion budgets", () => {
  const getter = vi.fn();
  for (const input of [
    {...conversion, table: {...conversion.table, columns: []}},
    {...conversion, table: {...conversion.table, columns: [conversion.table.columns[0], conversion.table.columns[0]]}},
    {...conversion, table: {...conversion.table, columns: [{...conversion.table.columns[0], calculatedFormula: "=1"}, conversion.table.columns[1]]}},
    {...conversion, table: {...conversion.table, range: {start: {row: -1, col: 0}, end: {row: 2, col: 1}}}},
    {...conversion, get table() {return getter();}},
  ]) expect(() => decodeTableRangeConversion(input, budget())).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => transformFormulaBindingReferences([binding], conversion, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("limit");
});
