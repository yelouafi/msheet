import { expect, it } from "vitest";
import { computePivotOutput } from "@msheet/pivot";
import { decodeDocumentPivotDefinition } from "../features/document-pivot-definition";
import { decodeDocumentPivotResult } from "../features/document-pivot-result";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
function fixture(filtered = false) {
  const output = computePivotOutput({fields: [{id: "region", name: "Region"}, {id: "city", name: "City"}],
    records: [{region: "North", city: "A"}, {region: "North", city: "B"}, {region: "South", city: "C"}],
    definition: {rowFieldIds: ["region", "city"], columnFieldIds: [],
      filters: filtered ? [{id: "rank", kind: "rank", fieldId: "region", measureId: "count", direction: "top", count: 1}] : [],
      measures: [{id: "count", sourceFieldId: "city", caption: "Count", summarizeBy: "count"}], subtotals: [{fieldId: "region", mode: "automatic"}]}});
  const definition = decodeDocumentPivotDefinition(JSON.parse(JSON.stringify(output.definition)), budget());
  return {output, definition, saved: JSON.parse(JSON.stringify(output.result)), decode: (input: unknown) => decodeDocumentPivotResult(input, definition, 3, budget())};
}

it("round-trips complete computed results including group aggregates and post-aggregate filters", () => {
  for (const filtered of [false, true]) {
    const {output, saved, decode} = fixture(filtered);
    expect(decode(saved)).toEqual(output.result);
  }
});

it("rejects source-count and effective-measure disagreement", () => {
  const {saved, decode} = fixture();
  for (const patch of [{sourceRecordCount: 4}, {includedRecordCount: 4}, {includedRecordCount: -1},
    {measures: []}, {measures: [{...saved.measures[0], caption: "Other"}]}]) expect(() => decode({...saved, ...patch})).toThrow(TypeError);
});

it("rejects late group-cell corruption while retaining source data and previous decoded results", () => {
  const {saved, decode} = fixture(), before = decode(saved);
  expect(saved.groupCells.length).toBeGreaterThan(0);
  saved.groupCells[0].coordinates.measureId = "missing";
  expect(() => decode(saved)).toThrow("measure");
  expect(before.groupCells[0].coordinates.measureId).toBe("count");
  expect(Object.isFrozen(before.groupCells[0])).toBe(true);
});

it("shares allocation limits across definition-linked hierarchy and cell decoding", () => {
  const {saved, definition} = fixture();
  expect(() => decodeDocumentPivotResult(saved, definition, 3, budget({maxMaterializedCells: 10}))).toThrow("maxMaterializedCells");
});
