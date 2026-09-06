import { expect, it, vi } from "vitest";
import { computePivotOutput, type PivotDefinition, type PivotSourceField, type PivotRecord } from "@msheet/pivot";
import { numberBackend } from "@msheet/core/numeric";
import { storeDomainData } from "../model/domain-data";
import { decodeDocumentPivotEffectiveFields } from "../features/document-pivot-effective-fields";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const decode = (input: unknown) => decodeDocumentPivotEffectiveFields(input, budget());
const n = numberBackend.fromNumber;

it("round-trips effective schemas produced by date, numeric and manual grouping", () => {
  const cases: {fields: PivotSourceField[]; records: PivotRecord[]; grouping: Partial<PivotDefinition>}[] = [
    {fields: [{id: "x", name: "Date", kind: "date"}], records: [{x: n(45000)}, {x: n(45031)}], grouping: {dateGroupings: [{fieldId: "x", levels: ["year", "month"]}]}},
    {fields: [{id: "x", name: "Amount", kind: "number"}], records: [{x: n(1)}, {x: n(2)}], grouping: {numericGroupings: [{fieldId: "x", start: n(0), end: n(10), step: n(5)}]}},
    {fields: [{id: "x", name: "Region", kind: "text"}], records: [{x: "A"}, {x: "B"}], grouping: {manualGroupings: [{fieldId: "x", fieldName: "Groups", groups: [{id: "g", name: "AB", items: ["A", "B"]}]}]}},
  ];
  for (const item of cases) {
    const output = computePivotOutput({...item, locale: "fr-FR", definition: {rowFieldIds: ["x"], columnFieldIds: [], filters: [],
      measures: [{id: "count", sourceFieldId: "x", caption: "Count", summarizeBy: "count"}], ...item.grouping}});
    expect(decode(JSON.parse(JSON.stringify(output.fields)))).toEqual(storeDomainData(output.fields));
  }
});

it("retains shared source columns/names and owns nested grouping labels", () => {
  const labels = Array.from({length: 12}, (_, index) => `Month ${index + 1}`);
  const input = [{id: "date", name: "Month", kind: "date", sourceColumn: 0},
    {id: "month", name: "Month", kind: "text", sourceColumn: 0, dateGrouping: {sourceFieldId: "date", level: "month", memberLabels: labels}}];
  const decoded = decode(input);
  expect(decoded).toEqual(input);
  labels[0] = "Changed";
  expect(decoded[1].dateGrouping?.memberLabels?.[0]).toBe("Month 1");
  expect(Object.isFrozen(decoded[1].dateGrouping)).toBe(true);
});

it.each([
  {kind: "unknown"}, {sourceColumn: -1}, {displayFormat: false},
  {dateGrouping: {sourceFieldId: "x", level: "week"}},
  {dateGrouping: {sourceFieldId: "x", level: "month", memberLabels: ["Only one"]}},
  {numericGrouping: {sourceFieldId: "x", start: n(1), end: n(0), step: n(1)}},
  {manualGrouping: {sourceFieldId: "x", groups: []}},
  {manualGrouping: {sourceFieldId: "x", groups: [{id: "g", name: "A"}, {id: "g", name: "B"}]}},
].map(patch => ({patch})))("rejects invalid effective field metadata: $patch", ({patch}) => {
  expect(() => decode([{id: "f", name: "Field", ...patch}])).toThrow(TypeError);
});

it("rejects duplicate identities, nested getters and label allocation exhaustion", () => {
  expect(() => decode([{id: "f", name: "A"}, {id: "f", name: "B"}])).toThrow(TypeError);
  const getter = vi.fn(() => "month"), group = {sourceFieldId: "x"}; Object.defineProperty(group, "level", {get: getter});
  expect(() => decode([{id: "f", name: "A", dateGrouping: group}])).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivotEffectiveFields([{id: "f", name: "A", dateGrouping: {sourceFieldId: "x", level: "month", memberLabels: new Array(12)}}],
    budget({maxMaterializedCells: 2}))).toThrow("maxMaterializedCells");
});
