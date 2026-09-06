import { expect, it } from "vitest";
import { createPivotMemberId, normalizePivotDefinition } from "@msheet/pivot";
import { copySheetPivotDefinition } from "../features/sheet-copy-pivot-definition";
import { decodeDocumentPivotDefinition } from "../features/document-pivot-definition";
import { validateDocumentSlicerFilters } from "../features/document-slicer-filters";
import { ownData } from "../internal/owned-data";
import { storeDomainData } from "../model/domain-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const member = (fieldId: string) => createPivotMemberId([{fieldId, itemKey: "string:1:g"}]);
const definition = () => storeDomainData(normalizePivotDefinition({rowFieldIds: ["g:manual-group", "d:date-group:year"], columnFieldIds: ["n:numeric-group"],
  filters: [{id: "filter", kind: "slicerItems", slicerId: "object", fieldId: "g", mode: "include", items: ["g"]}],
  measures: [{id: "sum", sourceFieldId: "amount", caption: "g", summarizeBy: "sum", valueCalculation: {kind: "runningTotal", baseFieldId: "g:manual-group"}}],
  collapsedRowMemberIds: [member("g:manual-group"), "retired"], collapsedColumnMemberIds: [member("n:numeric-group")],
  subtotals: [{fieldId: "g:manual-group", mode: "automatic"}], sort: [{fieldId: "g:manual-group", direction: "ascending", by: {kind: "value", measureId: "sum"}}],
  dateGroupings: [{fieldId: "d", levels: ["year"]}], numericGroupings: [{fieldId: "n", start: {kind: "number", value: 0}, end: {kind: "number", value: 10}, step: {kind: "number", value: 2}}],
  manualGroupings: [{fieldId: "g", fieldName: "Grouped", groups: [{id: "group", name: "Group", items: ["g", "other"]}]}],
  showItemsWithNoDataFieldIds: ["g:manual-group"], reportLayout: "outline"}));

it("copies all source and grouped field references while preserving measure and member values", () => {
  const source = definition(), before = JSON.stringify(source);
  const copy = copySheetPivotDefinition(source, "new-pivot", {g: "new-g", d: "new-d", n: "new-n", amount: "new-amount"}, {object: "new-object"}, budget());
  expect(copy.definition).toMatchObject({rowFieldIds: ["new-g:manual-group", "new-d:date-group:year"], columnFieldIds: ["new-n:numeric-group"],
    filters: [{id: "pivot-slicer-filter:new-object", slicerId: "new-object", fieldId: "new-g", items: ["g"]}],
    measures: [{id: "sum", sourceFieldId: "new-amount", caption: "g", valueCalculation: {baseFieldId: "new-g:manual-group"}}],
    collapsedRowMemberIds: [member("new-g:manual-group"), "retired"], collapsedColumnMemberIds: [member("new-n:numeric-group")],
    subtotals: [{fieldId: "new-g:manual-group"}], sort: [{fieldId: "new-g:manual-group", by: {measureId: "sum"}}],
    dateGroupings: [{fieldId: "new-d"}], numericGroupings: [{fieldId: "new-n"}],
    manualGroupings: [{fieldId: "new-g", groups: [{id: "group", items: ["g", "other"]}]}], showItemsWithNoDataFieldIds: ["new-g:manual-group"]});
  expect(decodeDocumentPivotDefinition(JSON.parse(JSON.stringify(copy.definition)), budget())).toEqual(copy.definition);
  expect(copy.fields["g:manual-group"]).toBe("new-g:manual-group");
  expect(() => validateDocumentSlicerFilters({"new-object": ownData({id: "new-object", kind: "slicer", name: "Slicer", sheetId: "copy", zIndex: 1,
    anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 200, height: 200},
    slicer: {sourceId: "new-source", fieldId: "new-g", pivotTableIds: ["new-pivot"], selectedMemberKeys: ["string:1:g"]}})},
    {"new-pivot": ownData({id: "new-pivot", sourceId: "new-source", definition: copy.definition})}, budget())).not.toThrow();
  expect(JSON.stringify(source)).toBe(before);
});

it("keeps shared-source field references and external slicers while bounding copy work", () => {
  const source = definition();
  const copied = copySheetPivotDefinition(source, "copy", {}, {}, budget());
  expect(copied.definition).toEqual({...source, filters: source.filters.map(filter => ({...filter, id: "pivot-slicer-filter:object"}))});
  expect(() => copySheetPivotDefinition(source, "copy", {g: "same", d: "same"}, {}, budget())).toThrow("Conflicting");
  expect(() => copySheetPivotDefinition(source, "copy", {g: "new"}, {},
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 100})))).toThrow("maxExpressionSteps");
  expect(source.rowFieldIds).toEqual(["g:manual-group", "d:date-group:year"]);
});
