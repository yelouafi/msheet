import { expect, it } from "vitest";
import { rewriteFormulaOwnerNames } from "@msheet/formula-language";
import { AxisSplice } from "../internal/axis-splice";
import { copySheetFormulaBindings } from "../features/sheet-copy-bindings";
import { prepareStructuralFormulaBindings, extendStructuralFormulaBindings, readStructuralFormulaBinding, renameStructuralFormulaBindings } from "../features/structural-formula-bindings";
import { decodeDocumentFormulaBindings } from "../features/document-formula-binding";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const source = {id: "s", name: "Renamed"}, target = {id: "copy", name: "Copied"};
const owners = {source, target, tables: [{from: "Sales", to: "Sales_Copy"}], pivotIds: {}};

it("copies prior structural and rename history without changing any resolved instance", () => {
  const original = {id: "s", name: "Original"};
  const bindings = prepareStructuralFormulaBindings({formula: "=SUM(Original!$A$4:A1)+SUM(Sales[Amount])", anchor: {row: 0, col: 0}, host: original, target: original},
    [{start: {row: 0, col: 0}, end: {row: 12, col: 0}}], "row", new AxisSplice("delete", 20, 3, 2), budget());
  const renamed = renameStructuralFormulaBindings(bindings, source.id, original.name, source.name, budget());
  const copied = copySheetFormulaBindings(renamed, owners, budget());
  for (let index = 0; index < renamed.length; index++) {
    expect(copied[index].basis.host.id).toBe(target.id);
    for (let row = renamed[index].range.start.row; row <= renamed[index].range.end.row; row++) {
      const cell = {row, col: 0};
      expect(readStructuralFormulaBinding(copied[index], cell, budget())).toBe(rewriteFormulaOwnerNames(
        readStructuralFormulaBinding(renamed[index], cell, budget()), {sheets: [{from: source.name, to: target.name}], tables: owners.tables}));
    }
  }
  expect(renamed[0].basis.host.id).toBe(source.id);
  expect(Object.isFrozen(copied[0].transforms)).toBe(true);
  const decoded = decodeDocumentFormulaBindings(JSON.parse(JSON.stringify(copied)), target.id, copied.map(binding => binding.range), {rows: 18, cols: 5}, budget());
  expect(decoded).toEqual(copied);
});

it("applies future structural changes only to the copied host", () => {
  const original = prepareStructuralFormulaBindings({formula: "=A6", anchor: {row: 0, col: 0}, host: source, target: source},
    [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], "row", new AxisSplice("insert", 20, 10, 1), budget());
  const copied = copySheetFormulaBindings(original, owners, budget());
  const changed = extendStructuralFormulaBindings(copied, target, "row", new AxisSplice("insert", 21, 0, 2), budget());
  expect(changed[0].range.start.row).toBe(2);
  expect(readStructuralFormulaBinding(changed[0], {row: 2, col: 0}, budget())).toBe("=A8");
  expect(readStructuralFormulaBinding(original[0], {row: 0, col: 0}, budget())).toBe("=A6");
  expect(() => copySheetFormulaBindings(original, {...owners, tables: [{from: "A", to: "B"}, {from: "B", to: "C"}]}, budget())).toThrow("fresh");
});
