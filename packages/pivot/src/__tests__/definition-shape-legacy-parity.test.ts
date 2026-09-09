import {expect, it} from "vitest";
import {normalizePivotDefinition, createPersistedPivotDefinition, PIVOT_DEFINITION_SCHEMA_VERSION, type PivotDefinition} from "../index";
const sparse: PivotDefinition = {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]};
it("normalizes the original sparse definition into the exact complete shape", () => {
  expect(normalizePivotDefinition(sparse)).toEqual({rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}],
    collapsedRowMemberIds: [], collapsedColumnMemberIds: [], grandTotalMode: "rowsAndColumns", subtotals: [], reportLayout: "tabular", repeatItemLabels: true, dateGroupings: [], numericGroupings: [], manualGroupings: [], showItemsWithNoDataFieldIds: [], sort: [],
    style: {styleId: "none", showRowHeaders: true, showColumnHeaders: true, bandedRows: false, bandedColumns: false}});
});
it("emits the original versioned grouping and value-calculation definition", () => {
  const authored: PivotDefinition = {...sparse, measures: [{...sparse.measures[0], valueCalculation: {kind: "percentDifferenceFrom", baseFieldId: "region", baseItem: {kind: "item", value: "North"}}}],
    collapsedRowMemberIds: ["region:north"], sort: [{fieldId: "region", direction: "descending", by: {kind: "label"}}],
    numericGroupings: [{fieldId: "amount", start: {kind: "number", value: 0}, end: {kind: "number", value: 100}, step: {kind: "number", value: 10}}],
    manualGroupings: [{fieldId: "region", fieldName: "Region Groups", groups: [{id: "region:manual-group:1", name: "Group1", items: ["East", "North"]}]}]};
  const persisted = createPersistedPivotDefinition(authored);
  expect(PIVOT_DEFINITION_SCHEMA_VERSION).toBe(6);
  expect(persisted).toEqual({...normalizePivotDefinition(authored), schemaVersion: 6});
  expect(persisted).toMatchObject({schemaVersion: 6, grandTotalMode: "rowsAndColumns", reportLayout: "tabular", repeatItemLabels: true, collapsedRowMemberIds: ["region:north"],
    measures: [{valueCalculation: {kind: "percentDifferenceFrom", baseFieldId: "region", baseItem: {kind: "item", value: "North"}}}], sort: [{fieldId: "region", direction: "descending", by: {kind: "label"}}],
    numericGroupings: [{fieldId: "amount", start: {kind: "number", value: 0}, end: {kind: "number", value: 100}, step: {kind: "number", value: 10}}],
    manualGroupings: [{fieldId: "region", fieldName: "Region Groups", groups: [{id: "region:manual-group:1", name: "Group1", items: ["East", "North"]}]}]});
});
