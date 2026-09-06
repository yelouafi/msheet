import { expect, it, vi } from "vitest";
import { SUPPORTED_PIVOT_DATE_GROUPING_LEVELS } from "@msheet/pivot";
import { decodeDocumentPivotGroupings } from "../features/document-pivot-groupings";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const n = (value: number) => ({kind: "number", value});
const numeric = () => ({fieldId: "amount", start: n(-10), end: n(100), step: n(2.5)});
const manual = () => ({fieldId: "region", fieldName: " Region groups ", groups: [{id: "g", name: " North ", items: ["A", "B"]}]});
const decode = (dates: unknown = [], numbers: unknown = [], groups: unknown = []) => decodeDocumentPivotGroupings(dates, numbers, groups, budget());

it("retains every supported date hierarchy, numeric precision and manual group order", () => {
  for (const levels of SUPPORTED_PIVOT_DATE_GROUPING_LEVELS) {
    const dates = [{fieldId: "date", levels}], numbers = [numeric()], groups = [manual()];
    expect(decode(JSON.parse(JSON.stringify(dates)), numbers, groups)).toEqual({dateGroupings: dates, numericGroupings: numbers, manualGroupings: groups});
  }
  expect(decode()).toEqual({dateGroupings: [], numericGroupings: [], manualGroupings: []});
});

it("retains typed manual members without conflating text, numbers, booleans or blanks", () => {
  const groups = [{...manual(), groups: [{id: "g", name: "Mixed", items: [n(1), "1", false, null, "", {kind: "error", type: "#REF!", message: "saved"}]}]}];
  expect(decode([], [], groups).manualGroupings).toEqual(groups);
});

it.each([
  [{fieldId: "date", levels: ["month", "year"]}], [{fieldId: "date", levels: ["year", "year"]}],
  [{fieldId: "date", levels: []}], [{fieldId: "date", levels: ["week"]}],
].map(input => ({input})))("rejects invalid date hierarchies: $input", ({input}) => {
  expect(() => decode(input)).toThrow(TypeError);
});

it.each([
  {start: n(100)}, {end: n(-20)}, {step: n(0)}, {step: n(-1)}, {step: 2}, {start: n(Infinity)},
].map(patch => ({patch})))("rejects invalid numeric grouping: $patch", ({patch}) => {
  expect(() => decode([], [{...numeric(), ...patch}])).toThrow(TypeError);
});

it("rejects competing groupings and manual group/member identity conflicts", () => {
  expect(() => decode([{fieldId: "amount", levels: ["year"]}], [numeric()])).toThrow(TypeError);
  expect(() => decode([], [numeric(), numeric()])).toThrow(TypeError);
  expect(() => decode([], [], [{...manual(), groups: []}])).toThrow(TypeError);
  expect(() => decode([], [], [{...manual(), groups: [{id: "g", name: "N", items: ["A"]}]}])).toThrow(TypeError);
  expect(() => decode([], [], [{...manual(), groups: [{id: "g", name: "N", items: [n(0), n(-0)]}]}])).toThrow("multiple");
  const groups = [{id: "g", name: "N", items: ["A", "B"]}, {id: "h", name: "S", items: ["B", "C"]}];
  expect(() => decode([], [], [{...manual(), groups}])).toThrow("multiple");
});

it("owns nested metadata and rejects getters and resource exhaustion", () => {
  const numbers = [numeric()], groups = [manual()], decoded = decode([], numbers, groups);
  numbers[0].step.value = 99; groups[0].groups[0].items.push("C");
  expect(decoded.numericGroupings[0].step.value).toBe(2.5);
  expect(decoded.manualGroupings[0].groups[0].items).toEqual(["A", "B"]);
  expect(Object.isFrozen(decoded.manualGroupings[0].groups[0])).toBe(true);
  const getter = vi.fn(() => "A"), items = ["A", "B"]; Object.defineProperty(items, "0", {get: getter});
  expect(() => decode([], [], [{...manual(), groups: [{id: "g", name: "N", items}]}])).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivotGroupings([], [], [manual()], budget({maxMaterializedCells: 3}))).toThrow("maxMaterializedCells");
  expect(() => decodeDocumentPivotGroupings([], [], [manual()], budget({maxDependencyEdges: 1}))).toThrow("maxDependencyEdges");
});
