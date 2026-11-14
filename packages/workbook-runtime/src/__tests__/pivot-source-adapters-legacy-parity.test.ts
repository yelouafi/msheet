import {expect, it} from "vitest";
import {computePivotResult, type ResolvedPivotSource} from "@msheet/pivot";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {preparePivotSource} from "../features/pivot-source";
import {preparePivotSourceDefinition} from "../features/pivot-source-definition";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {restoreDomainData} from "../model/domain-data";
import type {PivotSourceDefinition, WorkbookCommand} from "../commands";
const sheetId = "sheet-1", bounds = {start: {row: 0, col: 0}, end: {row: 3, col: 2}};
const values = [["Region", "Product", "Sales"], ["North", "A", "10"], ["North", "B", "20"], ["South", "A", "7"]];
const setup = () => new WorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: []}, () => {});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {expect((await runtime.execute(command)).status).toBe("committed");}
async function matrix(runtime: WorkbookRuntime, rows: string[][], r = 0, c = 0) {
  await commit(runtime, {kind: "cells.write", sheetId, writes: rows.flatMap((row, i) => row.map((input, j) => ({row: r + i, col: c + j, input})))});
}
function source(id: string, definition: PivotSourceDefinition) {
  const result = preparePivotSourceDefinition(id, 1, definition); expect(result.status).toBe("prepared");
  if (result.status !== "prepared") throw Error(JSON.stringify(result)); return result.source;
}
function capture(runtime: WorkbookRuntime, source: Parameters<typeof preparePivotSource>[0]["source"]) {
  const state = runtime.read().state, table = source.kind === "table" ? state.document.tables[source.tableId] : undefined;
  const id = source.kind === "table" ? table?.sheetId : source.sheetId;
  return preparePivotSource({source, table, sheet: id ? state.document.sheets[id] : undefined,
    calculatedCells: id ? state.calculation.cells[id] : null, generated: id ? state.calculation.generated[id] : undefined,
    budget: createCalculationBudget(resolveCalculationLimits())});
}
async function visibility(runtime: WorkbookRuntime) {
  await commit(runtime, {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]});
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId}, range: bounds, hasHeaders: true, criteria: {0: {type: "equals", value: "North"}}});
  expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({3: true});
}
const fields = (ids: string[]) => ids.map((id, i) => ({id, kind: i === 2 ? "number" : "text", name: values[0][i], sourceColumn: i}));
const records = (ids: string[]) => values.slice(1).map(row => Object.fromEntries(row.map((value, i) => [ids[i], i === 2 ? {kind: "number", value: Number(value)} : value])));
it("resolves the original reversed range and all hidden or filtered records into stable kernel fields", async () => {
  const runtime = setup();
  try {
    await matrix(runtime, values.map((row, i) => i === 1 ? ["North", "A", "=5+5"] : row)); await visibility(runtime);
    const ids = [1, 2, 3].map(n => `sales-range:field:${n}`), descriptor = source("sales-range", {kind: "range", sheetId, range: {start: bounds.end, end: bounds.start}, fieldIds: ids});
    expect(descriptor).toMatchObject({range: bounds});
    const resolved = capture(runtime, descriptor);
    expect(resolved.fields).toEqual(fields(ids)); expect(resolved.headerRow).toBe(0);
    expect(resolved.dataRange).toEqual({start: {row: 1, col: 0}, end: {row: 3, col: 2}});
    expect(resolved.sourceRows).toEqual([1, 2, 3]); expect(resolved.records).toEqual(records(ids));
    const domain = restoreDomainData<Pick<ResolvedPivotSource, "fields" | "records">>({fields: resolved.fields, records: resolved.records});
    const result = computePivotResult({fields: domain.fields, records: domain.records, definition: {rowFieldIds: [ids[0]], columnFieldIds: [ids[1]], filters: [],
      measures: [{id: "sales-sum", sourceFieldId: ids[2], caption: "Sum of Sales", summarizeBy: "sum"}]}});
    expect(result.cells.at(-1)?.value).toEqual({kind: "number", value: 37});
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Area"}]});
    expect(capture(runtime, descriptor).fields[0]).toEqual({id: ids[0], kind: "text", name: "Area", sourceColumn: 0});
    expect(resolved.fields[0].name).toBe("Region");
  } finally {runtime.dispose();}
});
it("owns the original numeric source record as an immutable value without changing workbook revision", async () => {
  const runtime = setup();
  try {
    await matrix(runtime, [["Metric"], ["42"]]);
    const descriptor = source("owned-records", {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["owned-records:field:1"]});
    const before = runtime.snapshot(), resolved = capture(runtime, descriptor), value = resolved.records[0][resolved.fields[0].id];
    expect(value).toEqual({kind: "number", value: 42}); expect(Object.isFrozen(value)).toBe(true);
    expect(() => {(value as {value: number}).value = 99;}).toThrow(TypeError);
    expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 42});
  } finally {runtime.dispose();}
});
it("resolves original table column identities and excludes headers and totals while including hidden body rows", async () => {
  const runtime = setup();
  try {
    await matrix(runtime, values);
    await commit(runtime, {kind: "table.create", sheetId, ...bounds, name: "SalesData", hasHeaders: true});
    await commit(runtime, {kind: "table.setTotalsVisible", tableId: "table-1", visible: true}); await visibility(runtime);
    const descriptor = source("sales-table-source", {kind: "table", tableId: "table-1"}), resolved = capture(runtime, descriptor), ids = ["column_1", "column_2", "column_3"];
    expect(resolved.fields).toEqual(fields(ids)); expect(resolved.headerRow).toBe(0);
    expect(resolved.dataRange).toEqual({start: {row: 1, col: 0}, end: {row: 3, col: 2}});
    expect(resolved.sourceRows).toEqual([1, 2, 3]); expect(resolved.records).toEqual(records(ids));
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Area"}]});
    expect(capture(runtime, descriptor).fields[0]).toEqual({id: "column_1", kind: "text", name: "Area", sourceColumn: 0});
    expect(resolved.fields[0].name).toBe("Region");
  } finally {runtime.dispose();}
});
it("uses original headerless table metadata and includes both data rows at their sheet offsets", async () => {
  const runtime = setup();
  try {
    await matrix(runtime, [["North", "10"], ["South", "20"]], 5, 2);
    await commit(runtime, {kind: "table.create", sheetId, start: {row: 5, col: 2}, end: {row: 6, col: 3}, name: "HeaderlessData", hasHeaders: false});
    const resolved = capture(runtime, source("headerless-source", {kind: "table", tableId: "table-1"}));
    expect(resolved.fields).toEqual([{id: "column_1", kind: "text", name: "Column1", sourceColumn: 2}, {id: "column_2", kind: "number", name: "Column2", sourceColumn: 3}]);
    expect(resolved.headerRow).toBeNull(); expect(resolved.sourceRows).toEqual([5, 6]);
    expect(resolved.records).toEqual([{column_1: "North", column_2: {kind: "number", value: 10}}, {column_1: "South", column_2: {kind: "number", value: 20}}]);
  } finally {runtime.dispose();}
});
it("preserves the original date field semantics and exact serial-number records", async () => {
  const runtime = setup();
  try {
    await matrix(runtime, [["Date", "Sales"], ["2026-01-01", "10"], ["2026-01-02", "20"]]);
    const ids = ["dated-sales:field:1", "dated-sales:field:2"];
    const resolved = capture(runtime, source("dated-sales", {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ids}));
    expect(resolved.fields).toEqual([{id: ids[0], kind: "date", name: "Date", sourceColumn: 0, displayFormat: "m/d/yy"}, {id: ids[1], kind: "number", name: "Sales", sourceColumn: 1}]);
    expect(resolved.records).toEqual([{[ids[0]]: {kind: "number", value: 46023}, [ids[1]]: {kind: "number", value: 10}}, {[ids[0]]: {kind: "number", value: 46024}, [ids[1]]: {kind: "number", value: 20}}]);
  } finally {runtime.dispose();}
});
it("infers original calculated dates from display format while retaining numeric formula metrics", async () => {
  const runtime = setup();
  try {
    await matrix(runtime, [["Raw Date", "Calculated Date", "Metric"], ["2026-01-01", "=A2", "=1+1"], ["2026-01-02", "=A3", "=2+2"]]);
    await commit(runtime, {kind: "cells.format", sheetId, writes: [1, 2].flatMap(row => [{row, col: 1, format: {displayFormat: "yyyy-mm-dd"}}, {row, col: 2, format: {displayFormat: "0.00"}}])});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})).toMatchObject({source: {kind: "formula"}, format: {displayFormat: "yyyy-mm-dd"}});
    const ids = ["calculated-dates:field:1", "calculated-dates:field:2"];
    const resolved = capture(runtime, source("calculated-dates", {kind: "range", sheetId, range: {start: {row: 0, col: 1}, end: {row: 2, col: 2}}, fieldIds: ids}));
    expect(resolved.fields).toEqual([{displayFormat: "yyyy-mm-dd", id: ids[0], kind: "date", name: "Calculated Date", sourceColumn: 1}, {displayFormat: "0.00", id: ids[1], kind: "number", name: "Metric", sourceColumn: 2}]);
    expect(resolved.records).toEqual([{[ids[0]]: {kind: "number", value: 46023}, [ids[1]]: {kind: "number", value: 2}}, {[ids[0]]: {kind: "number", value: 46024}, [ids[1]]: {kind: "number", value: 4}}]);
  } finally {runtime.dispose();}
});
it("accepts original typed headers and reports exact duplicate and blank header positions", async () => {
  const runtime = setup();
  const descriptor = (id: string, row: number) => source(id, {kind: "range", sheetId, range: {start: {row, col: 0}, end: {row: row + 1, col: 1}}, fieldIds: [`${id}:field:1`, `${id}:field:2`]});
  try {
    await matrix(runtime, [["2025", "TRUE"], ["1", "2"]]);
    expect(capture(runtime, descriptor("typed-headers", 0)).fields.map(field => field.name)).toEqual(["2025", "TRUE"]);
    await matrix(runtime, [["Region", "region"]], 4);
    const before = runtime.snapshot();
    expect(() => capture(runtime, descriptor("duplicate-headers", 4))).toThrowError(expect.objectContaining({code: "duplicateHeader", fieldIndex: 1}));
    expect(runtime.snapshot()).toBe(before);
    await matrix(runtime, [["Region"]], 7);
    const blankBefore = runtime.snapshot();
    expect(() => capture(runtime, descriptor("blank-header", 7))).toThrowError(expect.objectContaining({code: "emptyHeader", fieldIndex: 1}));
    expect(runtime.snapshot()).toBe(blankBefore);
  } finally {runtime.dispose();}
});
it("reports the original missing table, missing sheet, field-count mismatch and negative range failures", () => {
  const runtime = setup();
  try {
    const before = runtime.snapshot();
    expect(() => capture(runtime, source("missing-table-source", {kind: "table", tableId: "missing-table"}))).toThrowError(expect.objectContaining({code: "missingTable"}));
    expect(() => capture(runtime, source("missing-sheet-source", {kind: "range", sheetId: "missing-sheet", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["missing-sheet-source:field:1"]}))).toThrowError(expect.objectContaining({code: "missingSheet"}));
    const malformed = {id: "bad-field-count", kind: "range" as const, revision: 1, sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["only-one"], refreshPolicy: "manual" as const};
    expect(() => capture(runtime, malformed)).toThrowError(expect.objectContaining({code: "fieldCountMismatch"}));
    expect(preparePivotSourceDefinition("outside-grid", 1, {kind: "range", sheetId, range: {start: {row: -1, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["a", "b"]})).toMatchObject({status: "rejected", code: "invalidPivotSource"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
