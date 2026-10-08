import { expect, it, vi } from "vitest";
import { computePivotOutput } from "@msheet/pivot";
import { storeDomainData } from "../model/domain-data";
import { decodeDocumentPivotSourceMembers } from "../features/document-pivot-source-members";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const decode = (input: unknown) => decodeDocumentPivotSourceMembers(input, ["x"], 3, budget());

it("round-trips computed source members independently of filtered result counts", () => {
  const output = computePivotOutput({fields: [{id: "x", name: "Region"}], records: [{x: "A"}, {x: "A"}, {x: "B"}],
    definition: {rowFieldIds: ["x"], columnFieldIds: [], filters: [{id: "f", kind: "axisItems", fieldId: "x", mode: "include", items: ["A"]}],
      measures: [{id: "count", sourceFieldId: "x", caption: "Count", summarizeBy: "count"}]}});
  expect(output.result.includedRecordCount).toBe(2);
  expect(decode(JSON.parse(JSON.stringify(output.sourceMembers)))).toEqual(storeDomainData(output.sourceMembers));
});

it("preserves typed members, order and representative error messages with owned values", () => {
  const input = [{fieldId: "x", value: {kind: "number", value: 1}, count: 1}, {fieldId: "x", value: "1", count: 1},
    {fieldId: "x", value: {kind: "error", type: "#REF!", message: "saved"}, count: 1}];
  const decoded = decode(input);
  expect(decoded).toEqual(input);
  input[0].count = 2;
  expect(decoded[0].count).toBe(1); expect(Object.isFrozen(decoded[2].value)).toBe(true);
  expect(decodeDocumentPivotSourceMembers([], ["x"], 0, budget())).toEqual([]);
});

it.each([
  [], [{fieldId: "missing", value: null, count: 3}], [{fieldId: "x", value: null, count: 0}],
  [{fieldId: "x", value: null, count: 2}], [{fieldId: "x", value: null, count: 4}],
  [{fieldId: "x", value: null, count: 1.5}], [{fieldId: "x", value: 1, count: 3}],
  [{fieldId: "x", value: null, count: 1}, {fieldId: "x", value: null, count: 2}],
  [{fieldId: "x", value: {kind: "error", type: "#REF!", message: "one"}, count: 1}, {fieldId: "x", value: {kind: "error", type: "#REF!", message: "two"}, count: 2}],
].map(input => ({input})))("rejects incomplete or inconsistent source-member counts: $input", ({input}) => {
  expect(() => decode(input)).toThrow(TypeError);
});

it("rejects getters and enforces per-field coverage with shared resource limits", () => {
  const getter = vi.fn(() => 3), input = {fieldId: "x", value: null}; Object.defineProperty(input, "count", {get: getter});
  expect(() => decode([input])).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivotSourceMembers([{fieldId: "x", value: null, count: 3}], ["x", "y"], 3, budget())).toThrow("cover");
  expect(() => decodeDocumentPivotSourceMembers([{fieldId: "x", value: null, count: 3}], ["x"], 3, budget({maxMaterializedCells: 1}))).toThrow("maxMaterializedCells");
});
