import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
const source = {kind: "range" as const, sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["month", "sales"], refreshPolicy: "manual" as const};
const definition = {rowFieldIds: ["month"], columnFieldIds: [], filters: [], measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum" as const}]};
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [["Month", "Sales"], ["Jan", "10"], ["Feb", "=5*4"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))})).status).toBe("committed");
  return runtime;
}
it("previews source schema from calculated cells without publication or temporary identities", async () => {
  const runtime = await fixture(), before = runtime.snapshot(), data = before.pivotSource(source);
  expect(data).toMatchObject({ok: true, rowCount: 2, headerRow: 0, fields: [{id: "month", kind: "text"}, {id: "sales", kind: "number"}]});
  if (!data.ok) throw new Error(data.message);
  expect(Object.keys(data).sort()).toEqual(["dataRange", "fields", "headerRow", "ok", "rowCount", "sheetId", "source"]);
  expect(data.source).not.toHaveProperty("id"); expect(data.source).not.toHaveProperty("revision");
  expect(Object.isFrozen(data.fields[0])).toBe(true); expect(runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "Revenue"}]});
  expect(before.pivotSource(source)).toEqual(data);
  expect(runtime.snapshot().pivotSource(source)).toMatchObject({ok: true, fields: [{name: "Month"}, {name: "Revenue"}]});
});
it("creates the worksheet and computed report in one publication with exact undo/redo", async () => {
  const runtime = await fixture(), before = runtime.snapshot(), notifications: number[] = [];
  const unsubscribe = runtime.subscribe(() => notifications.push(runtime.snapshot().revision));
  const outcome = await runtime.execute({kind: "pivot.createOnNewSheet", name: "Revenue", sheetName: "Report", source, definition});
  expect(outcome.status).toBe("committed"); if (outcome.status !== "committed") throw new Error("Expected commit");
  expect(notifications).toHaveLength(1);
  const after = runtime.snapshot();
  expect(after.sheets.map(sheet => sheet.name)).toEqual(["Sheet1", "Report"]);
  expect(after.pivotEditor("pivot-1")?.report).toMatchObject({name: "Revenue", sheetId: "sheet-2", anchor: {row: 0, col: 0}});
  expect(after.cell("sheet-2", {row: 2, col: 1})?.value).toEqual({kind: "number", value: 20});
  expect((await runtime.restore(outcome.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(outcome.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document()); unsubscribe();
});
it("rejects failed report creation without leaving a worksheet or consuming identities", async () => {
  const runtime = await fixture(), before = runtime.snapshot();
  for (const command of [
    {sheetName: "Report", definition: {...definition, rowFieldIds: ["missing"]}},
    {sheetName: "Sheet1", definition},
    {sheetName: "Report", definition, source: {...source, sheetId: "missing"}},
  ]) {
    expect((await runtime.execute({kind: "pivot.createOnNewSheet", name: "Revenue", source, ...command})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
  }
  expect((await runtime.execute({kind: "pivot.createOnNewSheet", name: "Revenue", sheetName: "Report", source, definition})).status).toBe("committed");
  expect(runtime.snapshot().pivotEditor("pivot-1")?.report.sheetId).toBe("sheet-2");
});
it("reports invalid source previews without changing the workbook", async () => {
  const runtime = await fixture(), before = runtime.snapshot();
  expect(before.pivotSource({...source, sheetId: "__proto__"})).toMatchObject({ok: false});
  expect(before.pivotSource({...source, range: {...source.range, end: {row: 50, col: 1}}})).toMatchObject({ok: false, code: "invalidRange"});
  expect(before.pivotSource({kind: "table", tableId: "missing"})).toMatchObject({ok: false, code: "missingTable"});
  expect(runtime.snapshot()).toBe(before);
});
it("previews table fields by stable column identity and excludes the totals row", async () => {
  const runtime = await fixture();
  expect((await runtime.execute({kind: "table.create", sheetId: "sheet-1", name: "SalesData", start: {row: 0, col: 0}, end: {row: 2, col: 1}})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true})).status).toBe("committed");
  const snapshot = runtime.snapshot(), preview = snapshot.pivotSource({kind: "table", tableId: "table-1"});
  expect(preview).toMatchObject({ok: true, rowCount: 2, source: {kind: "table", tableId: "table-1", refreshPolicy: "manual"}});
  if (!preview.ok) throw new Error(preview.message);
  expect(preview.fields.map(field => field.id)).toEqual(snapshot.tables["table-1"].columns.map(column => column.id));
  expect(preview.dataRange).toEqual({start: {row: 1, col: 0}, end: {row: 2, col: 1}});
  expect(runtime.snapshot()).toBe(snapshot);
});
it("generates range field identities under the read budget", async () => {
  const runtime = await fixture(), snapshot = runtime.snapshot();
  expect(snapshot.pivotSource({kind: "range", sheetId: "sheet-1", range: source.range})).toMatchObject({ok: true,
    source: {fieldIds: ["field-1", "field-2"]}, fields: [{id: "field-1"}, {id: "field-2"}]});
  expect(snapshot.pivotSource({kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: Number.MAX_SAFE_INTEGER - 1}}}))
    .toMatchObject({ok: false, code: "calculationLimit"});
  expect(runtime.snapshot()).toBe(snapshot);
});
