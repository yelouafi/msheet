import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createFormulaEnvironment} from "../formula-environment";
import {decodeNameReferenceRename, rewriteRenamedNameReferences} from "../features/name-reference-rename";
import {transformFormulaBindingReferences} from "../features/formula-binding-reference-transform";
import {readStructuralFormulaBinding, renameStructuralFormulaBindings} from "../features/structural-formula-bindings";
import {decodeDocumentFormulaBinding} from "../features/document-formula-binding";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";

const registry = createFormulaEnvironment(FORMULA_FUNCTION_PACKS);
const budget = () => createCalculationBudget(resolveCalculationLimits());
const input = {kind: "renameName" as const, oldName: "Rate", newName: "Tax", scope: {kind: "workbook" as const}, workbookName: "Book",
  sheets: [{id: "a", name: "Data", hasLocalName: false}, {id: "b", name: "Local", hasLocalName: true}]};

it("uses captured scope while preserving strings, qualified local names, and lexical bindings", () => {
  const transform = decodeNameReferenceRename(input, budget());
  const formula = '=Rate+Book!Rate+Local!Rate+Missing!Rate+LAMBDA(Rate,Rate)(1)+LET(Rate,1,Rate)+N("Rate")';
  expect(rewriteRenamedNameReferences(formula, "a", transform, budget(), registry)).toBe(
    '=Tax+Book!Tax+Local!Rate+Missing!Rate+LAMBDA(Rate,Rate)(1)+LET(Rate,1,Rate)+N("Rate")');
  expect(rewriteRenamedNameReferences(formula, "b", transform, budget(), registry)).toBe(
    '=Rate+Book!Tax+Local!Rate+Missing!Rate+LAMBDA(Rate,Rate)(1)+LET(Rate,1,Rate)+N("Rate")');
});

it("replays rename followed by sheet lifecycle edits and validates persisted programs", () => {
  const host = {id: "b", name: "Local"}, cell = {row: 1, col: 1};
  const original = {range: {start: cell, end: cell}, basis: {formula: "=Rate+Book!Rate+A1", anchor: cell, host, target: host}, transforms: []};
  const renamed = transformFormulaBindingReferences([original], input, budget());
  const moved = renameStructuralFormulaBindings(renamed, "b", "Local", "Other", budget())[0];
  const decoded = decodeDocumentFormulaBinding(moved, "b", {rows: 10, cols: 10}, budget());
  expect(readStructuralFormulaBinding(decoded, cell, budget(), registry)).toBe("=Rate+Book!Tax+A1");
  expect(original.transforms).toEqual([]);
  expect(Object.isFrozen(renamed[0].transforms[0])).toBe(true);
});

it("rejects forged namespaces and accessor payloads without invoking them", () => {
  for (const value of [{...input, sheets: []}, {...input, oldName: "A1"}, {...input, sheets: [...input.sheets, input.sheets[0]]},
    {...input, scope: {kind: "worksheet", sheetId: "a"}}, {...input, workbookName: "Local"}, {...input, extra: true}])
    expect(() => decodeNameReferenceRename(value, budget())).toThrow(TypeError);
  const getter = vi.fn(() => input.sheets);
  const value = {...input}; Object.defineProperty(value, "sheets", {get: getter});
  expect(() => decodeNameReferenceRename(value, budget())).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeNameReferenceRename(input, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("Calculation limit");
});
