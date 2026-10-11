import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {createPivotSemanticLookupIndex, resolvePivotDataQuery, type PivotResult, type ResolvedPivotSourceField, type PivotResultCell} from "@msheet/pivot";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {createPivotDataResolver} from "../features/pivot-data-resolver";
import {createCalculationBudget, resolveCalculationLimits, CalculationLimitError} from "../model/calculation-limits";
import {restoreDomainData} from "../model/domain-data";
const sheetId = "sheet-1", pivotId = "pivot-1";
const [region, product, year, sales] = [1, 2, 3, 4].map(n => `get-pivot-data-sales:field:${n}`);
const items = [{field: "Region", item: "North"}, {field: "Product", item: "Apples"}, {field: "Year", item: numberBackend.fromNumber(2025)}];
const options = {locale: "en-US", numericBackend: numberBackend};
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 40, cols: 20}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [["Region", "Product", "Year", "Sales"], ["North", "Apples", "2025", "10"], ["North", "Oranges", "2025", "20"], ["South", "Apples", "2025", "30"], ["South", "Oranges", "2026", "40"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Sales Pivot", sheetId, anchor: {row: 8, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 4, col: 3}}, fieldIds: [region, product, year, sales]},
    definition: {rowFieldIds: [region, product], columnFieldIds: [year], filters: [], measures: [{id: "sales-raw", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum"}, {id: "sales-percent", sourceFieldId: sales, caption: "% of Grand Total", summarizeBy: "sum", valueCalculation: {kind: "percentOfGrandTotal"}}]}})).status).toBe("committed");
  return runtime;
}
function indexed(runtime: WorkbookRuntime) {
  const retained = runtime.read().state.calculation.pivots[pivotId];
  const result = restoreDomainData<PivotResult>(retained.result), sourceFields = restoreDomainData<ResolvedPivotSourceField[]>(retained.sourceSnapshot.fields);
  return {pivotTableId: pivotId, result, sourceFields, semanticIndex: createPivotSemanticLookupIndex(result, sourceFields, options)};
}
it("resolves the original detail through its semantic index without reading guarded result arrays", async () => {
  const runtime = await fixture();
  try {
    const state = indexed(runtime), unreadable = new Proxy<readonly PivotResultCell[]>([], {get() {throw Error("GETPIVOTDATA rescanned result cells");}});
    const queried = resolvePivotDataQuery({...state, result: {...state.result, cells: unreadable, groupCells: unreadable}}, {dataField: "Sum of Sales", items}, options);
    expect(queried).toMatchObject({ok: true, value: {kind: "number", value: 10}});
    expect(Object.isFrozen(state.semanticIndex)).toBe(true); expect(Object.isFrozen(state.semanticIndex.axisFieldIds)).toBe(true);
    expect(state.semanticIndex.axisFieldIds).toEqual([region, product, year]);
    expect(state.semanticIndex.semanticCellCount).toBe(state.result.cells.length + state.result.groupCells.length);
    const original = runtime.read().state, retained = original.calculation.pivots[pivotId]; let forbid = false;
    const guarded = {...retained, result: {...retained.result,
      get cells() {if (forbid) throw Error("Cached runtime lookup rescanned cells"); return retained.result.cells;},
      get groupCells() {if (forbid) throw Error("Cached runtime lookup rescanned group cells"); return retained.result.groupCells;},
    }};
    const budget = createCalculationBudget(resolveCalculationLimits()), resolve = createPivotDataResolver(original.document.pivotTables, {[pivotId]: guarded}, budget, "en-US");
    expect(resolve(sheetId, 8, 0, {dataField: "Sum of Sales", items})).toEqual({kind: "number", value: 10});
    const initial = createCalculationBudget(resolveCalculationLimits()).remaining("maxMaterializedCells");
    const firstCost = initial - budget.remaining("maxMaterializedCells"), materialization = budget.remaining("maxMaterializedCells"); forbid = true;
    expect(resolve(sheetId, 8, 0, {dataField: "Sum of Sales", items})).toEqual({kind: "number", value: 10});
    // The lookup is not rebuilt, yet its construction is charged again: a formula's cost does not depend on the cache.
    expect(firstCost).toBeGreaterThan(0);
    expect(materialization - budget.remaining("maxMaterializedCells")).toBe(firstCost);
  } finally {runtime.dispose();}
});
it("retains original direct detail coordinates, hidden subtotal, total, percent and ambiguous measure queries", async () => {
  const runtime = await fixture();
  try {
    const state = indexed(runtime), query = (dataField: string, selected = items) => resolvePivotDataQuery(state, {dataField, items: selected}, options);
    const detail = query("Sum of Sales"); expect(detail).toMatchObject({ok: true, value: {kind: "number", value: 10}, coordinates: {measureId: "sales-raw", row: [{fieldId: region}, {fieldId: product}], column: [{fieldId: year}]}});
    expect(query("Sum of Sales", [items[0], items[2]])).toMatchObject({ok: true, value: {kind: "number", value: 30}});
    expect(query("Sum of Sales", [])).toMatchObject({ok: true, value: {kind: "number", value: 100}});
    expect(query("% of Grand Total")).toMatchObject({ok: true, value: {kind: "number", value: 0.1}});
    expect(query("Sales", [])).toMatchObject({ok: false, error: {code: "ambiguousDataField"}});
    const before = runtime.read().state, budget = createCalculationBudget(resolveCalculationLimits());
    const oldResolve = createPivotDataResolver(before.document.pivotTables, before.calculation.pivots, budget, "en-US");
    expect(oldResolve(sheetId, 8, 0, {dataField: "Sum of Sales", items})).toEqual({kind: "number", value: 10});
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 3, input: "15"}]});
    expect((await runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId]})).status).toBe("committed");
    const after = runtime.read().state, fresh = createPivotDataResolver(after.document.pivotTables, after.calculation.pivots, createCalculationBudget(resolveCalculationLimits()), "en-US");
    expect(fresh(sheetId, 8, 0, {dataField: "Sum of Sales", items})).toEqual({kind: "number", value: 15});
    expect(oldResolve(sheetId, 8, 0, {dataField: "Sum of Sales", items})).toEqual({kind: "number", value: 10});
    expect(after.calculation.pivots[pivotId].resultRevision).toBe(before.calculation.pivots[pivotId].resultRevision + 1);
  } finally {runtime.dispose();}
});
it("rejects an undersized semantic-index allocation budget before iterating result cells", async () => {
  const runtime = await fixture();
  try {
    const state = runtime.read().state, retained = state.calculation.pivots[pivotId];
    const guarded = new Proxy(retained.result.cells, {get(target, key, receiver) {
      if (key === Symbol.iterator) throw Error("Unbudgeted result materialization");
      return Reflect.get(target, key, receiver);
    }});
    const results = {[pivotId]: {...retained, result: {...retained.result, cells: guarded}}};
    const resolve = createPivotDataResolver(state.document.pivotTables, results, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})), "en-US");
    expect(() => resolve(sheetId, 8, 0, {dataField: "Sum of Sales", items})).toThrow(CalculationLimitError);
  } finally {runtime.dispose();}
});
