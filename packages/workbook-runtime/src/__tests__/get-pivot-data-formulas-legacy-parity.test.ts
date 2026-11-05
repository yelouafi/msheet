import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACK as reference} from "@msheet/formula-pack-reference";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime} from "../index";
import {createPivotDataResolver} from "../features/pivot-data-resolver";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {WorkbookCommand} from "../commands";
const sheetId = "sheet-1", pivotId = "pivot-1", sourceId = "get-pivot-data-sales";
const [region, product, year, sales] = [1, 2, 3, 4].map(n => `${sourceId}:field:${n}`);
const detail = '=GETPIVOTDATA("Sum of Sales",A9,"Region","North","Product","Apples","Year",2025)';
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result;
}
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 40, cols: 20, formulaFunctionPacks: [reference]}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [["Region", "Product", "Year", "Sales"], ["North", "Apples", "2025", "10"], ["North", "Oranges", "2025", "20"], ["South", "Apples", "2025", "30"], ["South", "Oranges", "2026", "40"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await commit(runtime, {kind: "pivot.create", name: "Sales Pivot", sheetId, anchor: {row: 8, col: 0},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 4, col: 3}}, fieldIds: [region, product, year, sales]},
    definition: {rowFieldIds: [region, product], columnFieldIds: [year], filters: [], measures: [
      {id: "sales-raw", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum"},
      {id: "sales-percent", sourceFieldId: sales, caption: "% of Grand Total", summarizeBy: "sum", valueCalculation: {kind: "percentOfGrandTotal"}},
    ]}});
  return runtime;
}
const value = (runtime: WorkbookRuntime, row = 0, col = 10) => runtime.snapshot().cell(sheetId, {row, col})?.value;
async function restore(runtime: WorkbookRuntime, before: ReturnType<WorkbookRuntime["snapshot"]>, outcome: Awaited<ReturnType<typeof commit>>) {
  const doc = runtime.snapshot().document();
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(doc);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(doc)), {formulaFunctionPacks: [reference]}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(doc); loaded.runtime.dispose();}
}
it("evaluates the original detail formula and maps member, field and anchor failures to exact spreadsheet errors", async () => {
  const runtime = await fixture();
  try {
    const formulas = [detail, '=GETPIVOTDATA("Sum of Sales",A9,"Region","Atlantis")', '=GETPIVOTDATA("Sum of Sales",A9,"Unknown Field","North")', '=GETPIVOTDATA("Sum of Sales",K10)'];
    const before = runtime.snapshot(), outcome = await commit(runtime, {kind: "cells.write", sheetId, writes: formulas.map((input, row) => ({row, col: 10, input}))});
    expect(value(runtime)).toEqual({kind: "number", value: 10});
    expect(value(runtime, 1)).toMatchObject({kind: "error", type: "#REF!"});
    expect(value(runtime, 2)).toMatchObject({kind: "error", type: "#VALUE!"});
    expect(value(runtime, 3)).toMatchObject({kind: "error", type: "#REF!"});
    await restore(runtime, before, outcome);
  } finally {runtime.dispose();}
});
it("keeps the original detail query stable through compact descending collapsed layout and invalidates filtered members", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 10, input: detail}]});
    const initial = runtime.read().state, north = initial.calculation.pivots[pivotId].result.rowTree.find(member => member.value === "North")?.id;
    expect(north).toBeDefined();
    const definition = {...initial.document.pivotTables[pivotId].definition, reportLayout: "compact" as const, collapsedRowMemberIds: [north!], sort: [{fieldId: region, direction: "descending" as const, by: {kind: "label" as const}}]};
    const before = runtime.snapshot(), outcome = await commit(runtime, {kind: "pivot.setDefinitions", updates: [{pivotId, definition}]});
    expect(value(runtime)).toEqual({kind: "number", value: 10}); await restore(runtime, before, outcome);
    const beforeFilter = runtime.snapshot(), filtered = await commit(runtime, {kind: "pivot.setDefinitions", updates: [{pivotId, definition: {...definition, filters: [{id: "only-south", kind: "axisItems", fieldId: region, mode: "include", items: ["South"]}]}}]});
    expect(value(runtime)).toMatchObject({kind: "error", type: "#REF!"}); await restore(runtime, beforeFilter, filtered);
  } finally {runtime.dispose();}
});
it("publishes original manual Pivot refresh and its dependent formula as one coherent revision", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 10, input: detail}]}); expect(value(runtime)).toEqual({kind: "number", value: 10});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 3, input: "15"}]}); expect(value(runtime)).toEqual({kind: "number", value: 10});
    const before = runtime.snapshot(), observed = vi.fn(() => ({formula: value(runtime), result: runtime.snapshot().document().results.pivots[pivotId]})), stop = runtime.subscribe(observed);
    const refreshed = await commit(runtime, {kind: "pivot.refresh", pivotIds: [pivotId]}); stop(); expect(observed).toHaveBeenCalledOnce();
    expect(value(runtime)).toEqual({kind: "number", value: 15}); expect(runtime.snapshot().revision).toBe(before.revision + 1);
    const cell = runtime.read().state.calculation.pivots[pivotId].result.cells.find(cell => cell.coordinates.measureId === "sales-raw"
      && cell.coordinates.row.at(-1)?.value === "Apples" && cell.coordinates.row[0]?.value === "North"
      && typeof cell.coordinates.column[0]?.value === "object" && cell.coordinates.column[0]?.value !== null
      && "value" in cell.coordinates.column[0].value && cell.coordinates.column[0].value.value === 2025);
    expect(cell?.value).toEqual({kind: "number", value: 15});
    expect(observed.mock.results[0].value).toEqual({formula: {kind: "number", value: 15}, result: runtime.snapshot().document().results.pivots[pivotId]});
    await restore(runtime, before, refreshed);
  } finally {runtime.dispose();}
});
it("queries original localized year and month labels through measure and source aliases and a formula", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: [reference]}, () => {});
  try {
    await commit(runtime, {kind: "workbook.setSettings", settings: {locale: "en-US", dateOrderPreference: "mdy"}});
    const ids = ["get-pivot-data-dates:field:1", "get-pivot-data-dates:field:2"];
    await commit(runtime, {kind: "cells.write", sheetId, writes: [["Order Date", "Sales"], ["1/15/2025", "10"], ["2/20/2025", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit(runtime, {kind: "pivot.create", name: "Pivot", sheetId, anchor: {row: 6, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ids},
      definition: {rowFieldIds: [ids[0]], columnFieldIds: [], filters: [], measures: [{id: "grouped-sales", sourceFieldId: ids[1], caption: "Sum of Sales", summarizeBy: "sum"}], dateGroupings: [{fieldId: ids[0], levels: ["year", "month"]}]}});
    const state = runtime.read().state, resolve = createPivotDataResolver(state.document.pivotTables, state.calculation.pivots, createCalculationBudget(resolveCalculationLimits()), "en-US");
    for (const dataField of ["Sum of Sales", "Sales"]) {
      const queried = resolve(sheetId, 6, 0, {dataField, items: [{field: "Years", item: "2025"}, {field: "Months", item: "January"}]});
      expect(queried).toEqual({kind: "number", value: 10});
    }
    const january = state.calculation.pivots[pivotId].layout.cells.find(cell => cell.role === "value" && cell.coordinates?.row.some(member => member.displayValue === "January"));
    expect(january).toBeDefined();
    const generated = runtime.snapshot().pivotFormulaReference(sheetId, {row: 6 + january!.offset.row, col: january!.offset.col}, sheetId);
    expect(generated).toContain('"Months","January"');
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 8, input: `=${generated}`} ]});
    expect(value(runtime, 1, 8)).toEqual({kind: "number", value: 10});
    const before = runtime.snapshot(), outcome = await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 8, input: '=GETPIVOTDATA("Sum of Sales",A7,"Years","2025","Months","January")'}]});
    expect(value(runtime, 0, 8)).toEqual({kind: "number", value: 10}); await restore(runtime, before, outcome);
  } finally {runtime.dispose();}
});

it("GETPIVOTDATA generated from a quoted backslash item resolves that exact item", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: [reference]}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [
      ["Item", "Sales"], ['a"b\\c', "17"], ['a"bc', "99"],
    ].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit(runtime, {kind: "pivot.create", name: "Quoted items", sheetId, anchor: {row: 6, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["item", "sales"]},
      definition: {rowFieldIds: ["item"], columnFieldIds: [], filters: [], measures: [
        {id: "sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"},
      ]}});
    const cells = runtime.read().state.calculation.pivots[pivotId].layout.cells.filter(cell => cell.role === "value"
      && cell.coordinates?.row.some(member => member.displayValue === 'a"b\\c'));
    expect(cells).toHaveLength(1);
    const formula = runtime.snapshot().pivotFormulaReference(sheetId, {row: 6 + cells[0].offset.row, col: cells[0].offset.col}, sheetId);
    expect(formula).toBe('GETPIVOTDATA("Sum of Sales",$A$7,"Item","a""b\\c")');
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 8, input: `=${formula}`} ]});
    expect(value(runtime, 0, 8)).toEqual({kind: "number", value: 17});
  } finally {runtime.dispose();}
});
