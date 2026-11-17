import {expect, it} from "vitest";
import type {DataValidationCondition} from "@msheet/core/types";
import {validationFormulaBasis, validationListFormula, type ValidationFormulaSlot} from "../features/validation-formula-basis";

it.each<{label: string; condition: DataValidationCondition; slots: {id: string; formula: string}[]; anchor?: {row: number; col: number}; anchored: boolean; needsImplicitAnchor: boolean}>([
  {label: "literal list", condition: {kind: "list", source: {kind: "literal", values: ["East", "West"]}}, slots: [], anchored: false, needsImplicitAnchor: false},
  {label: "reference list", condition: {kind: "list", source: {kind: "reference", formula: "=Source!$A$2:$A$4"}, formulaAnchor: {row: 0, col: 0}}, slots: [{id: "reference", formula: "=Source!$A$2:$A$4"}], anchor: {row: 0, col: 0}, anchored: true, needsImplicitAnchor: false},
  {label: "named list", condition: {kind: "list", source: {kind: "namedRange", name: " Limits "}}, slots: [{id: "namedRange", formula: "=Limits"}], anchored: false, needsImplicitAnchor: false},
  {label: "boolean", condition: {kind: "boolean"}, slots: [], anchored: false, needsImplicitAnchor: false},
  {label: "literal numbers", condition: {kind: "number", mode: "decimal", operator: "between", operand: {kind: "literal", value: 2}, operand2: {kind: "literal", value: 9}}, slots: [], anchored: true, needsImplicitAnchor: false},
  {label: "anchored literals", condition: {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "literal", value: 2}, formulaAnchor: {row: 3, col: 4}}, slots: [], anchor: {row: 3, col: 4}, anchored: true, needsImplicitAnchor: false},
  {label: "first formula operand", condition: {kind: "number", mode: "decimal", operator: "between", operand: {kind: "formula", formula: "=B2"}, operand2: {kind: "literal", value: 9}}, slots: [{id: "operand", formula: "=B2"}], anchored: true, needsImplicitAnchor: true},
  {label: "second formula operand", condition: {kind: "number", mode: "decimal", operator: "between", operand: {kind: "literal", value: 2}, operand2: {kind: "formula", formula: "=C2"}}, slots: [{id: "operand2", formula: "=C2"}], anchored: true, needsImplicitAnchor: true},
  {label: "both formula operands", condition: {kind: "number", mode: "decimal", operator: "between", operand: {kind: "formula", formula: "=B2"}, operand2: {kind: "formula", formula: "=C2"}, formulaAnchor: {row: 1, col: 0}}, slots: [{id: "operand", formula: "=B2"}, {id: "operand2", formula: "=C2"}], anchor: {row: 1, col: 0}, anchored: true, needsImplicitAnchor: false},
  {label: "custom formula", condition: {kind: "customFormula", formula: "=A2>0", formulaAnchor: {row: 1, col: 0}}, slots: [{id: "formula", formula: "=A2>0"}], anchor: {row: 1, col: 0}, anchored: true, needsImplicitAnchor: false},
])("describes slots and preserves round-trip identity for $label", ({condition, slots, anchor, anchored, needsImplicitAnchor}) => {
  const basis = validationFormulaBasis(condition);
  expect(basis.slots).toEqual(slots);
  expect(basis.anchor).toEqual(anchor);
  expect(basis.anchored).toBe(anchored);
  expect(basis.needsImplicitAnchor).toBe(needsImplicitAnchor);
  if (!anchored) expect(basis.rebuild(undefined, {row: 4, col: 2})).toBe(condition);
  expect(basis.rebuild()).toBe(condition);
  expect(basis.rebuild(slot => slot.formula)).toBe(condition);
});

it("rewrites both operands and their anchor without changing the source condition", () => {
  const condition: DataValidationCondition = {kind: "number", mode: "decimal", operator: "between", operand: {kind: "formula", formula: "=B2"}, operand2: {kind: "formula", formula: "=C2"}};
  const basis = validationFormulaBasis(condition);
  expect(basis.needsImplicitAnchor).toBe(true);
  expect(basis.rebuild(slot => slot.id === "operand" ? "=D5" : "=E5", {row: 4, col: 2})).toEqual({kind: "number", mode: "decimal", operator: "between", operand: {kind: "formula", formula: "=D5"}, operand2: {kind: "formula", formula: "=E5"}, formulaAnchor: {row: 4, col: 2}});
  expect(condition).toEqual({kind: "number", mode: "decimal", operator: "between", operand: {kind: "formula", formula: "=B2"}, operand2: {kind: "formula", formula: "=C2"}});
});

it("keeps named-list labels and invalid names out of expression projection", () => {
  const condition: DataValidationCondition = {kind: "list", source: {kind: "namedRange", name: "Limits"}};
  const basis = validationFormulaBasis(condition);
  expect(basis.anchored).toBe(false);
  expect(basis.rebuild(() => "=Other", {row: 4, col: 2})).toBe(condition);
  expect(validationListFormula({kind: "list", source: {kind: "namedRange", name: "A1+1"}})).toBeUndefined();
  expect(validationFormulaBasis({kind: "list", source: {kind: "namedRange", name: "A1+1"}}).slots).toEqual([]);
});

it("rebuilds a named list without invoking the expression rewrite callback", () => {
  const condition: DataValidationCondition = {kind: "list", source: {kind: "namedRange", name: "Choices"}};
  const basis = validationFormulaBasis(condition);
  expect(basis.slots).toEqual([{id: "namedRange", formula: "=Choices"}]);
  expect(basis.rebuild(() => { throw new Error("Named-list slots are not editable expressions"); }))
    .toStrictEqual({kind: "list", source: {kind: "namedRange", name: "Choices"}});
});

it("rejects an unhandled formula slot when rebuilding", () => {
  const condition: DataValidationCondition = {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=B2"}};
  const basis = validationFormulaBasis(condition);
  basis.slots.push({id: "unknown", formula: "=C2"} as unknown as ValidationFormulaSlot);
  expect(basis.slots).toHaveLength(2);
  expect(() => basis.rebuild()).toThrow("Unhandled validation formula slot: unknown");
});

it("rewrites custom text and anchors literal operands independently of formula presence", () => {
  const custom = validationFormulaBasis({kind: "customFormula", formula: "=A2>0", formulaAnchor: {row: 1, col: 0}});
  expect(custom.anchored).toBe(true);
  expect(custom.needsImplicitAnchor).toBe(false);
  expect(custom.rebuild(() => "=B5>1", {row: 4, col: 1})).toEqual({kind: "customFormula", formula: "=B5>1", formulaAnchor: {row: 4, col: 1}});
  const literal = validationFormulaBasis({kind: "number", mode: "decimal", operator: "equal", operand: {kind: "literal", value: 2}});
  expect(literal.anchored).toBe(true);
  expect(literal.needsImplicitAnchor).toBe(false);
  expect(literal.rebuild(undefined, {row: 4, col: 1})).toEqual({kind: "number", mode: "decimal", operator: "equal", operand: {kind: "literal", value: 2}, formulaAnchor: {row: 4, col: 1}});
  const second = validationFormulaBasis({kind: "number", mode: "decimal", operator: "between", operand: {kind: "literal", value: 2}, operand2: {kind: "formula", formula: "=C2"}});
  expect(second.needsImplicitAnchor).toBe(true);
});

it("preserves absent and explicitly undefined anchor fields on round trips", () => {
  const absent: DataValidationCondition = {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=B2"}};
  expect(validationFormulaBasis(absent).rebuild(() => "=C3")).toStrictEqual({kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=C3"}});
  expect(validationFormulaBasis({...absent, formulaAnchor: undefined}).rebuild(() => "=C3")).toStrictEqual({kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=C3"}, formulaAnchor: undefined});
});
