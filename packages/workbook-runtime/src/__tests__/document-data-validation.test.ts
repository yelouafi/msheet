import { expect, it, vi } from "vitest";
import type { DataValidationCondition } from "@msheet/core/types";
import { decodeDocumentDataValidation } from "../features/document-data-validation";
import { prepareRowValidationPermutation } from "../features/row-validation-permutation";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { translateFormulaReferences } from "@msheet/formula-language";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const grid = {rows: 100, cols: 20};
const range = {start: {row: 3, col: 1}, end: {row: 3, col: 2}};
const rule = (condition: DataValidationCondition = {kind: "boolean"}) => ({id: "dv", ranges: [range], condition, invalidBehavior: "reject" as const, allowBlank: true});
const decode = (input: unknown) => decodeDocumentDataValidation(input, grid, budget());

it("retains the original formula coordinate basis across sorting and JSON decoding", () => {
  const moved = prepareRowValidationPermutation([rule({kind: "customFormula", formula: "=B4>$A$1", formulaAnchor: {row: 3, col: 1}})],
    {topLeft: {row: 1, col: 1}, bottomRight: {row: 3, col: 2}}, [3, 2, 1], budget());
  const decoded = decode(JSON.parse(JSON.stringify(moved)));
  expect(decoded).toEqual(moved);
  expect(decoded[0].ranges[0].start.row).toBe(1);
  const condition = decoded[0].condition;
  if (condition.kind !== "customFormula") throw new Error("Expected formula");
  expect(condition.formulaAnchor.row).toBe(3);
  expect(translateFormulaReferences(condition.formula, -2, 0)).toBe("=B2>$A$1");
});

it("preserves list order, duplicates, empty text, messages and broken source metadata", () => {
  const input = [
    {...rule({kind: "list", source: {kind: "literal", values: [" A ", "", " A "]}, values: [" A ", "", " A "]}), inputMessage: {title: "", message: " keep "}},
    {...rule({kind: "list", source: {kind: "range", sheetId: "deleted", range, broken: {code: "deletedRange"}}}), id: "broken"},
    {...rule({kind: "list", source: {kind: "namedRange", name: "Choices"}}), id: "named"},
    {...rule(), id: "checkbox", presentation: {kind: "checkbox"}},
  ];
  const decoded = decode(input);
  expect(decoded).toEqual(input);
  input[0].ranges.push(range);
  expect(decoded[0].ranges).toHaveLength(1);
  expect(Object.isFrozen(decoded[0].condition)).toBe(true);
});

it("preserves both numeric operands and implicit anchors without reparsing formulas", () => {
  for (const mode of ["wholeNumber", "decimal", "date", "time", "textLength"] as const) {
    const value = mode === "time" ? 0.5 : mode === "date" || mode === "textLength" ? 2 : 2.5;
    const input = [rule({kind: "number", mode, operator: "between", operand: {kind: "formula", formula: "=#REF!"}, operand2: {kind: "literal", value}})];
    expect(decode(input)).toEqual(input);
    expect(decode(input)[0].condition).not.toHaveProperty("formulaAnchor");
  }
});

it.each([
  {id: " "}, {ranges: []}, {allowBlank: null}, {invalidBehavior: "ignore"},
  {ranges: [{start: {row: 100, col: 0}, end: {row: 100, col: 1}}]},
  {condition: {kind: "boolean", formula: "=TRUE"}},
  {condition: {kind: "customFormula", formula: "TRUE", formulaAnchor: {row: 0, col: 0}}},
  {condition: {kind: "customFormula", formula: "=TRUE"}},
  {condition: {kind: "number", mode: "decimal", operator: "between", operand: {kind: "literal", value: 1}}},
  {condition: {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "literal", value: Infinity}}},
  {condition: {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "literal", value: 1, formula: "=1"}}},
  {condition: {kind: "list", source: {kind: "literal", values: ["A"]}, values: ["B"]}},
  {condition: {kind: "list", source: {kind: "range", sheetId: "s", range, broken: {code: "missing"}}}},
  {condition: {kind: "list", source: {kind: "namedRange", name: ""}}},
  {presentation: {kind: "dropdown"}}, {errorMessage: {message: false}},
].map(patch => ({patch})))("rejects invalid persisted validation rules: $patch", ({patch}) => {
  expect(() => decode([{...rule(), ...patch}])).toThrow(TypeError);
});

it("rejects duplicate identities, accessors and sparse lists without executing caller code", () => {
  expect(() => decode([rule(), rule()])).toThrow("identity");
  const getter = vi.fn(() => "=TRUE"), condition = {kind: "customFormula", formulaAnchor: {row: 0, col: 0}};
  Object.defineProperty(condition, "formula", {get: getter});
  expect(() => decode([{...rule(), condition}])).toThrow(TypeError);
  const values = ["A"];
  Object.defineProperty(values, "0", {get: getter});
  expect(() => decode([rule({kind: "list", source: {kind: "literal", values}})])).toThrow(TypeError);
  expect(() => decode(new Array(1))).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
});

it("bounds work by sparse metadata size, with shared limits across rules and list values", () => {
  const wideGrid = {rows: 1_000_000_000, cols: 1_000_000_000};
  const input = [{...rule(), ranges: [{start: {row: 0, col: 0}, end: {row: 999_999_999, col: 999_999_999}}]}];
  expect(decodeDocumentDataValidation(input, wideGrid, budget({maxMaterializedCells: 2}))).toEqual(input);
  expect(() => decodeDocumentDataValidation([rule({kind: "list", source: {kind: "literal", values: new Array(1000)}})], grid,
    budget({maxMaterializedCells: 10}))).toThrow("maxMaterializedCells");
});
