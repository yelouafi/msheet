import { expect, it, vi } from "vitest";
import { decodeDocumentPivotFilters } from "../features/document-pivot-filters";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const decode = (input: unknown) => decodeDocumentPivotFilters(input, budget());
const filter = () => ({id: "f", kind: "items", fieldId: "group", mode: "include", items: []});
const num = (value: number) => ({kind: "number", value});

it("retains report, axis and slicer ownership and typed selections exactly", () => {
  for (const kind of ["items", "axisItems", "slicerItems"]) for (const mode of ["include", "exclude"]) {
    const input = [{...filter(), kind, mode, items: [null, false, "", "East", num(1), {kind: "error", type: "#REF!"}, "East"],
      ...(kind === "slicerItems" ? {slicerId: "slicer"} : {})}];
    expect(decode(JSON.parse(JSON.stringify(input)))).toEqual(input);
  }
  expect(decode([filter()])).toEqual([filter()]);
});

it("preserves label operators, numeric bounds and rank directions without reordering", () => {
  for (const operator of ["equals", "notEquals", "beginsWith", "endsWith", "contains", "doesNotContain"]) {
    const input = [{id: "f", fieldId: "group", kind: "label", operator, value: " Keep "}];
    expect(decode(input)).toEqual(input);
  }
  for (const operator of ["equals", "notEquals", "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual", "between", "notBetween"]) {
    const input = [{id: "f", fieldId: "group", kind: "value", measureId: "sum", operator, value: num(10),
      ...(["between", "notBetween"].includes(operator) ? {secondValue: num(1)} : {})}];
    expect(decode(input)).toEqual(input);
  }
  for (const direction of ["top", "bottom"]) {
    const input = [{id: "f", fieldId: "group", kind: "rank", measureId: "sum", direction, count: 3}];
    expect(decode(input)).toEqual(input);
  }
});

it.each([
  {...filter(), id: ""}, {...filter(), fieldId: ""}, {...filter(), mode: "all"}, {...filter(), slicerId: "unused"},
  {...filter(), kind: "slicerItems"}, {...filter(), items: [1]},
  {id: "f", fieldId: "group", kind: "label", operator: "greaterThan", value: "a"},
  {id: "f", fieldId: "group", kind: "rank", measureId: "sum", direction: "top", count: 0},
  {id: "f", fieldId: "group", kind: "value", measureId: "sum", operator: "between", value: num(1)},
  {id: "f", fieldId: "group", kind: "value", measureId: "sum", operator: "equals", value: num(1), secondValue: num(2)},
  {id: "f", fieldId: "group", kind: "value", measureId: "sum", operator: "equals", value: {kind: "error", type: "#REF!"}},
].map(input => ({input})))("rejects invalid persisted filters: $input", ({input}) => {
  expect(() => decode([input])).toThrow(TypeError);
});

it("owns nested values and rejects duplicate IDs, getters, holes and exhausted budgets", () => {
  const items = [num(1)], input = [{...filter(), items}], decoded = decode(input);
  items[0].value = 2;
  expect(decoded[0]).toMatchObject({items: [num(1)]}); expect(Object.isFrozen(decoded[0])).toBe(true);
  expect(() => decode([filter(), filter()])).toThrow(TypeError);
  expect(() => decode(new Array(1))).toThrow(TypeError);
  const getter = vi.fn(() => num(1)); Object.defineProperty(items, "0", {get: getter});
  expect(() => decode([{...filter(), items}])).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivotFilters([{...filter(), items: new Array(1000)}], budget({maxMaterializedCells: 2}))).toThrow("maxMaterializedCells");
});
