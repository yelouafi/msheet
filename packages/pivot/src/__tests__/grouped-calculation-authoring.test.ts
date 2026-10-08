import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {validatePivotDefinition, getPivotDateGroupingFieldId, getPivotNumericGroupingFieldId, getPivotManualGroupingFieldId,
  type PivotDefinition} from "../index";
it("accepts only declared grouped axis levels as authored calculation bases", () => {
  const fields = [{id: "category", name: "Category"}, {id: "amount", name: "Amount"}];
  const base: PivotDefinition = {rowFieldIds: ["category"], columnFieldIds: [], filters: [],
    measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]};
  const grouped = [
    {definition: {...base, dateGroupings: [{fieldId: "category", levels: ["year", "month"] as const}]}, fieldId: getPivotDateGroupingFieldId("category", "month")},
    {definition: {...base, numericGroupings: [{fieldId: "category", start: numberBackend.fromNumber(0), end: numberBackend.fromNumber(10), step: numberBackend.fromNumber(2)}]}, fieldId: getPivotNumericGroupingFieldId("category")},
    {definition: {...base, manualGroupings: [{fieldId: "category", fieldName: "Group", groups: [{id: "g", name: "G", items: ["A", "B"]}]}]}, fieldId: getPivotManualGroupingFieldId("category")},
  ];
  for (const {definition, fieldId} of grouped) {
    const input = {...definition, measures: [{...base.measures[0]!, valueCalculation: {kind: "runningTotal" as const, baseFieldId: fieldId}}]};
    expect(() => validatePivotDefinition(fields, input, numberBackend)).not.toThrow();
    expect(() => validatePivotDefinition(fields, {...input, rowFieldIds: []}, numberBackend)).toThrow();
  }
  expect(() => validatePivotDefinition(fields, {...base, measures: [{...base.measures[0]!, valueCalculation: {kind: "runningTotal", baseFieldId: getPivotManualGroupingFieldId("category")}}]}, numberBackend)).toThrow();
});
it("accepts declared grouped axis filters without treating derived fields as report-filter sources", () => {
  const fields = [{id: "category", name: "Category"}, {id: "amount", name: "Amount"}];
  const fieldId = getPivotManualGroupingFieldId("category");
  const base: PivotDefinition = {rowFieldIds: ["category"], columnFieldIds: [], filters: [],
    measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}],
    manualGroupings: [{fieldId: "category", fieldName: "Group", groups: [{id: "g", name: "G", items: ["A", "B"]}]}]};
  const filters: PivotDefinition["filters"] = [
    {id: "items", fieldId, kind: "axisItems", mode: "exclude", items: []},
    {id: "label", fieldId, kind: "label", operator: "equals", value: "G"},
    {id: "value", fieldId, kind: "value", operator: "greaterThan", measureId: "sum", value: numberBackend.fromNumber(10)},
    {id: "rank", fieldId, kind: "rank", direction: "top", count: 1, measureId: "sum"},
  ];
  expect(() => validatePivotDefinition(fields, {...base, filters}, numberBackend)).not.toThrow();
  expect(() => validatePivotDefinition(fields, {...base, filters, manualGroupings: []}, numberBackend)).toThrow();
  expect(() => validatePivotDefinition(fields, {...base, filters: [{id: "report", fieldId, kind: "items", mode: "exclude", items: []}]}, numberBackend)).toThrow();
});
it("accepts declared grouped sort and subtotal targets and rejects undeclared levels", () => {
  const fields = [{id: "date", name: "Date"}, {id: "amount", name: "Amount"}];
  const base: PivotDefinition = {rowFieldIds: ["date"], columnFieldIds: [], filters: [],
    measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}], dateGroupings: [{fieldId: "date", levels: ["year", "month"]}],
    sort: [{fieldId: getPivotDateGroupingFieldId("date", "month"), direction: "ascending", by: {kind: "label"}}],
    subtotals: [{fieldId: getPivotDateGroupingFieldId("date", "year"), mode: "automatic"}],
    showItemsWithNoDataFieldIds: [getPivotDateGroupingFieldId("date", "month")]};
  expect(() => validatePivotDefinition(fields, base, numberBackend)).not.toThrow();
  expect(() => validatePivotDefinition(fields, {...base, dateGroupings: [{fieldId: "date", levels: ["year"]}]}, numberBackend)).toThrow();
  expect(() => validatePivotDefinition(fields, {...base, sort: [], subtotals: [{fieldId: "amount", mode: "automatic"}]}, numberBackend)).toThrow();
});
