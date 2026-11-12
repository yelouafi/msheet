import {expect, it} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand, type WorkbookSnapshot} from "../index";
import type {PivotDefinition, PivotTabularLayoutCell} from "@msheet/pivot";
import type {StoredDomain} from "../model/value";

const sheetId = "sheet-1";
async function fixture(filters: StoredDomain<PivotDefinition["filters"]> = []) {
  const runtime = createWorkbookRuntime({rows: 40, cols: 12, settings: {locale: "en-US"}}, () => {});
  const commit = async (command: WorkbookCommand) => {
    const result = await runtime.execute(command); expect(result.status).toBe("committed"); return result;
  };
  await commit({kind: "cells.write", sheetId, writes: [
    ["Region", "Product", "Sales"], ["North", "Apples", "10"], ["North", "Oranges", "20"],
    ["South", "Apples", "30"], ["South", "Oranges", "40"],
  ].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await commit({kind: "pivot.create", name: "Sales Pivot", sheetId, anchor: {row: 8, col: 0},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 4, col: 2}},
      fieldIds: ["region", "product", "sales"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region", "product"], columnFieldIds: [], filters,
      measures: [{id: "sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]}});
  return {runtime, commit};
}
function position(snapshot: WorkbookSnapshot, predicate: (cell: StoredDomain<PivotTabularLayoutCell>) => boolean) {
  const document = snapshot.document(), report = document.pivotTables["pivot-1"];
  const cell = document.results.pivots["pivot-1"].layout.cells.find(predicate);
  if (!cell) throw new Error("Missing test Pivot value");
  return {row: report.anchor.row + cell.offset.row, col: report.anchor.col + cell.offset.col};
}
const total = (snapshot: WorkbookSnapshot) => position(snapshot, cell => cell.role === "grandTotal");
it("generated Pivot values, range copies and detail literals have localized numeric editor text", async () => {
  const {runtime, commit} = await fixture();
  try {
    await commit({kind: "cells.write", sheetId, writes: [1, 2, 3, 4].map(row => ({row, col: 2, input: "0.125"}))});
    await commit({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
    await commit({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ","}});
    const snapshot = runtime.snapshot(), cell = total(snapshot);
    expect(snapshot.cell(sheetId, cell)?.value).toEqual({kind: "number", value: 0.5});
    expect(snapshot.cellEditorInput(sheetId, cell)).toBe("0,5");
    await commit({kind: "range.paste", source: snapshot.captureRange(sheetId, {start: cell, end: cell}), targetSheetId: sheetId, targetStart: {row: 20, col: 0}});
    const copied = runtime.snapshot();
    expect(copied.document().sheets[sheetId].cells.filter(c => c.row === 20)).toEqual([
      {row: 20, col: 0, data: {content: {kind: "literal", input: "0.5", value: {kind: "number", value: 0.5}}}},
    ]);
    expect(copied.cellEditorInput(sheetId, {row: 20, col: 0})).toBe("0,5");
    await commit({kind: "pivot.showDetails", sheetId, cell, sheetName: "Details"});
    const details = runtime.snapshot();
    expect(details.document().sheets["sheet-2"].cells).toHaveLength(15);
    expect([1, 2, 3, 4].map(row => details.cellEditorInput("sheet-2", {row, col: 2}))).toEqual(["0,125", "0,125", "0,125", "0,125"]);
    expect(details.document().sheets["sheet-2"].cells.filter(c => c.col === 2 && c.row > 0).map(c => c.data.content)).toEqual(
      Array(4).fill({kind: "literal", input: "0.125", value: {kind: "number", value: 0.125}}));
  } finally {runtime.dispose();}
});
it("reads exact detail and grand-total lineage through the public snapshot", async () => {
  const {runtime} = await fixture(), snapshot = runtime.snapshot();
  const detail = position(snapshot, cell => cell.role === "value" && cell.coordinates?.row[0]?.value === "North"
    && cell.coordinates.row[1]?.value === "Apples");
  expect(snapshot.canShowPivotDetails(sheetId, detail)).toBe(true);
  expect(snapshot.pivotDetails(sheetId, detail)).toMatchObject({ok: true, fields: [
    {name: "Region", kind: "text"}, {name: "Product", kind: "text"}, {name: "Sales", kind: "number"},
  ], records: [{sourceRow: 1, values: ["North", "Apples", {kind: "number", value: 10}]}]});
  const result = snapshot.pivotDetails(sheetId, total(snapshot));
  expect(snapshot.canShowPivotDetails(sheetId, total(snapshot))).toBe(true);
  expect(result.ok && result.records.map(record => record.sourceRow)).toEqual([1, 2, 3, 4]);
  expect(result.ok && Object.isFrozen(result.records[0].values[2])).toBe(true);
  expect(runtime.snapshot()).toBe(snapshot);
});
it("filters total lineage to visible members", async () => {
  const {runtime} = await fixture([{id: "over-fifty", kind: "value", fieldId: "region", measureId: "sum",
    operator: "greaterThan", value: {kind: "number", value: 50}}]);
  const snapshot = runtime.snapshot(), result = snapshot.pivotDetails(sheetId, total(snapshot));
  expect(result.ok && result.records.map(record => record.sourceRow)).toEqual([3, 4]);
});
it("returns original values for grouped detail members", async () => {
  const {runtime, commit} = await fixture();
  await commit({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {
    ...runtime.snapshot().pivotEditor("pivot-1")!.report.definition,
    manualGroupings: [{fieldId: "region", fieldName: "Groups", groups: [{id: "all", name: "All Regions", items: ["North", "South"]}]}],
  }}]});
  const snapshot = runtime.snapshot(), result = snapshot.pivotDetails(sheetId, position(snapshot, cell => cell.role === "value"
    && cell.coordinates?.row[0]?.displayValue === "All Regions" && cell.coordinates.row[1]?.value === "Apples"));
  expect(result.ok && result.records.map(record => [record.sourceRow, record.values[0]])).toEqual([[1, "North"], [3, "South"]]);
});
it("preserves manual refresh lineage across live edits, persistence, and history", async () => {
  const {runtime, commit} = await fixture(), before = runtime.snapshot(), cell = total(before), original = before.pivotDetails(sheetId, cell);
  await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "99"}]});
  const stale = runtime.snapshot();
  expect(stale.pivotDetails(sheetId, cell)).toEqual(original);
  const loaded = (await import("../WorkbookRuntime")).WorkbookRuntime.fromDocument(stale.document(), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") expect(loaded.runtime.snapshot().pivotDetails(sheetId, cell)).toEqual(original);
  const refreshed = await commit({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  const next = runtime.snapshot().pivotDetails(sheetId, cell);
  expect(next.ok && next.records[0].values[2]).toEqual({kind: "number", value: 99});
  expect(before.pivotDetails(sheetId, cell)).toEqual(original);
  if (refreshed.status === "committed") {
    await runtime.restore(refreshed.commit.history, "undo");
    expect(runtime.snapshot().pivotDetails(sheetId, cell)).toEqual(original);
  }
});
it("rejects non-value cells without changing the workbook", async () => {
  const {runtime} = await fixture(), snapshot = runtime.snapshot();
  const header = position(snapshot, cell => cell.role === "rowFieldHeader");
  expect(snapshot.canShowPivotDetails(sheetId, header)).toBe(false);
  expect(snapshot.pivotDetails(sheetId, header)).toMatchObject({ok: false, error: {code: "notValueCell"}});
  expect(await runtime.execute({kind: "pivot.showDetails", sheetId, cell: header, sheetName: "Details"})).toMatchObject({status: "rejected", code: "notValueCell"});
  expect(runtime.snapshot()).toBe(snapshot);
});
it("creates a literal extract in one atomic history step", async () => {
  const {runtime, commit} = await fixture();
  await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "=1+2", interpretation: "text"}]});
  await commit({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  const before = runtime.snapshot(), cell = total(before);
  expect(await runtime.execute({kind: "pivot.showDetails", sheetId, cell, sheetName: before.sheets[0].name})).toMatchObject({status: "rejected"});
  expect(runtime.snapshot()).toBe(before);
  const result = await commit({kind: "pivot.showDetails", sheetId, cell, sheetName: "Details"});
  const after = runtime.snapshot(), sheet = after.sheets.find(sheet => sheet.name === "Details")!;
  expect(sheet.id).toBe("sheet-2");
  expect(after.cell(sheet.id, {row: 0, col: 0})?.value).toBe("Region");
  for (let col = 0; col < 3; col++) {
    expect(after.format(sheet.id, {row: 0, col}).format?.bold).toBe(true);
    expect(after.format(sheet.id, {row: 1, col}).format?.bold).not.toBe(true);
  }
  expect(after.cell(sheet.id, {row: 1, col: 0})?.value).toBe("=1+2");
  expect(after.cell(sheet.id, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 10});
  if (result.status === "committed") {
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().sheets).toEqual(before.sheets);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().sheets).toEqual(after.sheets);
    expect(runtime.snapshot().document()).toEqual(after.document());
  }
});
it("extracts table-backed reports on another sheet using original table fields", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8}, () => {});
  const commit = async (command: WorkbookCommand) => expect((await runtime.execute(command)).status).toBe("committed");
  await commit({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["East", "10"], ["West", "20"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await commit({kind: "table.create", sheetId, name: "LocalSales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  const fields = runtime.snapshot().tables["table-1"].columns;
  await commit({kind: "pivot.createOnNewSheet", name: "Report", sheetName: "Report", source: {kind: "table", tableId: "table-1"},
    definition: {rowFieldIds: [fields[0].id], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: fields[1].id, caption: "Sales", summarizeBy: "sum"}]}});
  const snapshot = runtime.snapshot(), result = snapshot.pivotDetails("sheet-2", total(snapshot));
  expect(result).toMatchObject({ok: true, fields: [{id: fields[0].id, name: "Region"}, {id: fields[1].id, name: "Sales"}],
    records: [{sourceRow: 1, values: ["East", {kind: "number", value: 10}]}, {sourceRow: 2, values: ["West", {kind: "number", value: 20}]}]});
});
it("bounds detail reads and checks eligibility without preparing the source records", async () => {
  const {runtime} = await fixture(), before = runtime.snapshot(), document = before.document();
  const {createEmptyWorkbook} = await import("../model/create-workbook");
  const {createCalculationBudget, DEFAULT_CALCULATION_LIMITS, CalculationLimitError} = await import("../model/calculation-limits");
  const {readPivotDetails} = await import("../read-pivot-details");
  const {numberBackend} = await import("@msheet/core/numeric");
  const empty = createEmptyWorkbook(), state = {...empty,
    document: {...empty.document, pivotTables: document.pivotTables},
    calculation: {...empty.calculation, pivots: document.results.pivots}};
  const eligibility = createCalculationBudget(DEFAULT_CALCULATION_LIMITS), extraction = createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
  expect(readPivotDetails(state, sheetId, total(before), eligibility, numberBackend, true)).toBe(true);
  expect(readPivotDetails(state, sheetId, total(before), extraction, numberBackend, false).ok).toBe(true);
  expect(eligibility.remaining("maxMaterializedCells")).toBeGreaterThan(extraction.remaining("maxMaterializedCells"));
  const capped = createCalculationBudget({...DEFAULT_CALCULATION_LIMITS, maxMaterializedCells: 1});
  expect(() => readPivotDetails(state, sheetId, total(before), capped, numberBackend, false)).toThrow(CalculationLimitError);
  expect(runtime.snapshot()).toBe(before);
});
it("date-formatted Pivot range copies edit as regional dates; details remain General literals", async () => {
  const {runtime, commit} = await fixture();
  try {
    await commit({kind: "cells.write", sheetId, writes: [1, 2, 3, 4].map(row => ({row, col: 2, input: "45293"}))});
    await commit({kind: "cells.format", sheetId, writes: [1, 2, 3, 4].map(row => ({row, col: 2, format: {displayFormat: "m/d/yyyy"}}))});
    await commit({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...runtime.snapshot().pivotEditor("pivot-1")!.report.definition,
      measures: [{id: "sum", sourceFieldId: "sales", caption: "Date", summarizeBy: "min", displayFormat: "m/d/yyyy"}]}}]});
    await commit({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
    const snapshot = runtime.snapshot(), cell = total(snapshot);
    expect(snapshot.cell(sheetId, cell)?.value).toEqual({kind: "number", value: 45293});
    await commit({kind: "range.paste", source: snapshot.captureRange(sheetId, {start: cell, end: cell}), targetSheetId: sheetId, targetStart: {row: 20, col: 0}});
    expect(runtime.snapshot().cellEditorInput(sheetId, {row: 20, col: 0})).toBe("1/2/2024");
    expect(runtime.snapshot().cell(sheetId, {row: 20, col: 0})?.source).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 20, col: 0})?.format?.displayFormat).toBe("m/d/yyyy");
    await commit({kind: "pivot.showDetails", sheetId, cell, sheetName: "Dates"});
    const details = runtime.snapshot();
    expect(details.document().sheets["sheet-2"].cells).toHaveLength(15);
    expect([1, 2, 3, 4].map(row => details.cellEditorInput("sheet-2", {row, col: 2}))).toEqual(["45293", "45293", "45293", "45293"]);
    expect([1, 2, 3, 4].map(row => details.authoredFormat("sheet-2", {row, col: 2})?.displayFormat)).toEqual([undefined, undefined, undefined, undefined]);
  } finally {runtime.dispose();}
});
