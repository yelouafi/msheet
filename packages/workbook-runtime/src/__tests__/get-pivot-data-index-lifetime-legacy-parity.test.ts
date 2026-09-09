import {expect, it, vi} from "vitest";
import * as pivot from "@msheet/pivot";
import {numberBackend} from "@msheet/core/numeric";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {createPivotDataResolver} from "../features/pivot-data-resolver";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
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
it("owns one frozen semantic index per calculation resolver and isolates refreshed result revisions", async () => {
  const runtime = await fixture();
  const buildIndex = vi.spyOn(pivot, "createPivotSemanticLookupIndex");
  try {
    const before = runtime.read().state, retained = before.calculation.pivots[pivotId];
    const resolve = createPivotDataResolver(before.document.pivotTables, before.calculation.pivots,
      createCalculationBudget(resolveCalculationLimits()), options.locale, options.numericBackend);
    const query = {dataField: "Sum of Sales", items};
    expect(resolve(sheetId, 8, 0, query)).toEqual({kind: "number", value: 10});
    expect(buildIndex).toHaveBeenCalledTimes(1);
    const firstIndex = buildIndex.mock.results[0].value;
    expect(Object.isFrozen(firstIndex)).toBe(true);
    expect(Object.isFrozen(firstIndex.axisFieldIds)).toBe(true);
    expect(firstIndex.axisFieldIds).toEqual([region, product, year]);
    expect(firstIndex.semanticCellCount).toBe(retained.result.cells.length + retained.result.groupCells.length);
    expect(resolve(sheetId, 8, 0, query)).toEqual({kind: "number", value: 10});
    expect(buildIndex).toHaveBeenCalledTimes(1);
    expect(runtime.read().state.calculation.pivots[pivotId]).toBe(retained);

    expect((await runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId]})).status).toBe("committed");
    const after = runtime.read().state, refreshed = after.calculation.pivots[pivotId];
    expect(refreshed.resultRevision).toBe(retained.resultRevision + 1);
    const fresh = createPivotDataResolver(after.document.pivotTables, after.calculation.pivots,
      createCalculationBudget(resolveCalculationLimits()), options.locale, options.numericBackend);
    buildIndex.mockClear();
    expect(fresh(sheetId, 8, 0, query)).toEqual({kind: "number", value: 10});
    expect(buildIndex).toHaveBeenCalledTimes(1);
    const nextIndex = buildIndex.mock.results[0].value;
    expect(nextIndex).not.toBe(firstIndex);
    expect(Object.isFrozen(nextIndex)).toBe(true);
    expect(nextIndex.axisFieldIds).toEqual(firstIndex.axisFieldIds);
    expect(nextIndex.semanticCellCount).toBe(firstIndex.semanticCellCount);
    expect(fresh(sheetId, 8, 0, query)).toEqual({kind: "number", value: 10});
    expect(resolve(sheetId, 8, 0, query)).toEqual({kind: "number", value: 10});
    expect(buildIndex).toHaveBeenCalledTimes(1);
    expect(before.calculation.pivots[pivotId]).toBe(retained);
    expect(retained.resultRevision + 1).toBe(refreshed.resultRevision);
  } finally {buildIndex.mockRestore(); runtime.dispose();}
});
