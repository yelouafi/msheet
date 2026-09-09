import {expect, it} from "vitest";
import {mapLegacyNativePivots} from "../legacy-native-pivots";
import {NativeWorkbookFormatError} from "../native-envelope";
const sources = {"source-1": {id: "source-1", kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "sales", "amount"], revision: 1}};
function definition() {
  return {schemaVersion: 6, rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum", valueCalculation: {kind: "percentDifferenceFrom", baseFieldId: "region", baseItem: {kind: "item", value: "North"}}}],
    collapsedRowMemberIds: ["region:north"], collapsedColumnMemberIds: [], grandTotalMode: "rowsAndColumns", subtotals: [], reportLayout: "tabular", repeatItemLabels: true, dateGroupings: [], showItemsWithNoDataFieldIds: [],
    sort: [{fieldId: "region", direction: "descending", by: {kind: "label"}}], numericGroupings: [{fieldId: "amount", start: {kind: "number", value: 0}, end: {kind: "number", value: 100}, step: {kind: "number", value: 10}}],
    manualGroupings: [{fieldId: "region", fieldName: "Region Groups", groups: [{id: "region:manual-group:1", name: "Group1", items: ["East", "North"]}]}], style: {styleId: "none", showRowHeaders: true, showColumnHeaders: true, bandedRows: false, bandedColumns: false}};
}
const owner = (definition: unknown) => ({"pivot-1": {id: "pivot-1", name: "PivotTable1", sourceId: "source-1", sheetId: "sheet-1", anchor: {row: 0, col: 0}, definition, resultRevision: 1}});
it("removes legacy definition metadata while owning every original nested field", () => {
  const persisted = definition(), mapped = mapLegacyNativePivots(sources, owner(persisted));
  const restored = (mapped.pivotTables["pivot-1"] as {definition: ReturnType<typeof definition>}).definition;
  const {schemaVersion: _version, ...authored} = persisted;
  expect(restored).toEqual(authored); expect(restored).not.toHaveProperty("schemaVersion");
  expect(restored.collapsedRowMemberIds).not.toBe(persisted.collapsedRowMemberIds);
  expect(restored.sort[0]).not.toBe(persisted.sort[0]); expect(restored.sort[0].by).not.toBe(persisted.sort[0].by);
  expect(restored.measures[0].valueCalculation).toEqual(persisted.measures[0].valueCalculation); expect(restored.measures[0].valueCalculation).not.toBe(persisted.measures[0].valueCalculation);
  expect(restored.numericGroupings).toEqual(persisted.numericGroupings); expect(restored.numericGroupings[0]).not.toBe(persisted.numericGroupings[0]); expect(restored.numericGroupings[0].start).not.toBe(persisted.numericGroupings[0].start);
  expect(restored.manualGroupings).toEqual(persisted.manualGroupings); expect(restored.manualGroupings[0]).not.toBe(persisted.manualGroupings[0]); expect(restored.manualGroupings[0].groups[0].items).not.toBe(persisted.manualGroupings[0].groups[0].items);
  persisted.manualGroupings[0].groups[0].items[0] = "Changed"; persisted.numericGroupings[0].start.value = 9;
  expect(restored.manualGroupings[0].groups[0].items).toEqual(["East", "North"]); expect(restored.numericGroupings[0].start.value).toBe(0);
  expect(mapped.rebuildPivots).toEqual(["pivot-1"]); expect(mapped.retainedPivots).toEqual({});
});
it("rejects the original missing and unknown legacy definition versions", () => {
  const {schemaVersion: _version, ...unversioned} = definition();
  for (const invalid of [unversioned, {...definition(), schemaVersion: 7}]) {
    const before = JSON.stringify(invalid);
    expect(() => mapLegacyNativePivots(sources, owner(invalid))).toThrow(NativeWorkbookFormatError);
    try {mapLegacyNativePivots(sources, owner(invalid)); throw Error("Expected rejection");} catch (error) {expect(error).toMatchObject({code: "unsupported-version", message: "Unsupported legacy Pivot definition version."});}
    expect(JSON.stringify(invalid)).toBe(before);
  }
});
