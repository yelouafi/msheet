import { expect, it } from "vitest";
import { numberBackend, numericToApproxNumber } from "@msheet/core/numeric";
import { computePivotResult, createPivotSemanticLookupIndex, resolvePivotDataQuery, type PivotDataQueryState, type ResolvedPivotSourceField } from "../index";
const fields: ResolvedPivotSourceField[] = [
  {id: "region", name: "Region", kind: "text", sourceColumn: 0},
  {id: "sales", name: "Sales", kind: "number", sourceColumn: 1},
];
function fixture(): PivotDataQueryState {
  const result = computePivotResult({fields, records: [
    {region: "North", sales: numberBackend.fromNumber(10)}, {region: "South", sales: numberBackend.fromNumber(20)},
  ], definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Total", summarizeBy: "sum"}]}});
  return {pivotTableId: "report", result, sourceFields: fields};
}
const options = {numericBackend: numberBackend, locale: "en-US"};
it("resolves detail and grand totals independently of worksheet layout", () => {
  const state = fixture();
  const detail = resolvePivotDataQuery(state, {dataField: "Total", items: [{field: "Region", item: "North"}]}, options);
  expect(detail.ok).toBe(true); if (detail.ok) expect(numericToApproxNumber(detail.value as ReturnType<typeof numberBackend.fromNumber>)).toBe(10);
  const total = resolvePivotDataQuery(state, {dataField: "Sales"}, options);
  expect(total.ok).toBe(true); if (total.ok) expect(numericToApproxNumber(total.value as ReturnType<typeof numberBackend.fromNumber>)).toBe(30);
  expect(resolvePivotDataQuery(state, {dataField: "Total", items: [{field: "Region", item: "missing"}]}, options)).toMatchObject({ok: false, error: {code: "unknownItem"}});
  expect(resolvePivotDataQuery(state, {dataField: "Total", items: [{field: "Region", item: "North"}, {field: "Region", item: "North"}]}, options)).toMatchObject({ok: false, error: {code: "duplicateField"}});
});
it("owns captured cells and isolates query results from subsequent mutation", () => {
  const state = fixture(), result = state.result!;
  const index = createPivotSemanticLookupIndex(result, fields, options);
  const query = {dataField: "Total", items: [{field: "Region", item: "North"}]};
  const captured = {...state, semanticIndex: index};
  const first = resolvePivotDataQuery(captured, query, options);
  expect(first.ok).toBe(true); if (!first.ok) return;
  for (const cell of result.cells) cell.value = numberBackend.fromNumber(999);
  first.coordinates.row[0].displayValue = "changed";
  const second = resolvePivotDataQuery(captured, query, options);
  expect(second.ok).toBe(true); if (second.ok) {
    expect(numericToApproxNumber(second.value as ReturnType<typeof numberBackend.fromNumber>)).toBe(10);
    expect(second.coordinates.row[0].displayValue).toBe("North");
  }
});
