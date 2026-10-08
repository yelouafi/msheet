import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { PivotSourceDefinition, WorkbookCommand } from "../commands";
import { prepareTablePivotSource } from "../features/table-pivot-source";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
const source = () => ({kind: "region", sheetId: "sheet-1", headerRow: null,
  dataRange: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fields: [{id: "amount", name: "Amount", sourceColumn: 0}], refreshPolicy: "onSourceChange"} satisfies Extract<PivotSourceDefinition, {kind: "region"}>);

it("owns headerless source schemas and refreshes edits to the first record atomically", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "2"}, {row: 1, col: 0, input: "3"}]});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  const input = source();
  const pending = runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, source: input, definition});
  input.fields[0].name = "Changed";
  expect(await pending).toMatchObject({status: "committed"});
  const before = runtime.read().state;
  expect(before.calculation.pivots["pivot-1"].sourceSnapshot).toMatchObject({headerRow: null, sourceRows: [0, 1], fields: [{id: "amount", name: "Amount"}],
    records: [{amount: {value: 2}}, {amount: {value: 3}}]});
  let publications = 0; runtime.subscribe(() => publications++);
  const result = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]});
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  const after = runtime.read().state;
  expect(publications).toBe(1);
  expect(after.calculation.pivots["pivot-1"]).toMatchObject({sourceRevision: 2, sourceSnapshot: {records: [{amount: {value: 7}}, {amount: {value: 3}}]}});
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect(await runtime.execute({kind: "sheet.delete", sheetId: "sheet-1"})).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(after);
});

it("keeps empty schemas without inventing source occupancy or cell dependencies", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  expect(await runtime.execute({kind: "pivot.create", name: "Empty", sheetId: "sheet-1", anchor: {row: 0, col: 0}, source: {...source(), dataRange: null}, definition})).toMatchObject({status: "committed"});
  const before = runtime.read().state.calculation.pivots["pivot-1"];
  expect(before.sourceSnapshot).toMatchObject({records: [], sourceRows: [], dataRange: null, headerRow: null, fields: [{id: "amount", name: "Amount"}]});
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "99"}]})).toMatchObject({status: "committed"});
  expect(runtime.read().state.calculation.pivots["pivot-1"]).toBe(before);
  expect(await runtime.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-1", anchor: {row: 4, col: 0}}]})).toMatchObject({status: "committed"});
});

it("migrates a table source to fixed records without changing field IDs or retaining table ownership", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "5"}]},
    {kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 1, col: 0}},
    {kind: "sheet.create", name: "Report"},
  ]});
  expect(await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, source: {kind: "table", tableId: "table-1", refreshPolicy: "onSourceChange"},
    definition: {...definition, measures: [{...definition.measures[0], sourceFieldId: "column_1"}]}})).toMatchObject({status: "committed"});
  const before = runtime.read().state;
  const sheet = before.document.sheets["sheet-1"];
  const migrated = prepareTablePivotSource(before.document.pivotSources["pivot-source-1"], before.document.tables["table-1"],
    {rows: sheet.gridRows, cols: sheet.gridCols}, createCalculationBudget(resolveCalculationLimits()));
  let publications = 0; runtime.subscribe(() => publications++);
  const conversion = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "pivot.setSources", updates: [{sourceId: "pivot-source-1", source: migrated}]},
    {kind: "table.delete", tableIds: ["table-1"]},
  ]});
  expect(conversion.status).toBe("committed"); if (conversion.status !== "committed") return;
  expect(publications).toBe(1);
  const after = runtime.read().state;
  await runtime.restore(conversion.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(conversion.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  const captured = runtime.read().state.calculation.pivots["pivot-1"];
  expect(captured.sourceSnapshot.source.kind).toBe("region");
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Different caption"}]});
  expect(runtime.read().state.calculation.pivots["pivot-1"]).toBe(captured);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "8"}]});
  expect(runtime.read().state.calculation.pivots["pivot-1"].sourceSnapshot.records).toEqual([{column_1: {kind: "number", value: 8}}]);
});

it("rejects invalid regions and late batch failures without allocating identities", async () => {
  const runtime = new WorkbookRuntime({}, () => {}), before = runtime.read().state;
  for (const invalid of [{...source(), fields: []}, {...source(), headerRow: 0}, {...source(), fields: null}, {...source(), sheetId: "missing"}]) {
    expect(await runtime.execute({kind: "pivot.create", name: "Invalid", sheetId: "sheet-1", anchor: {row: 5, col: 5}, source: invalid, definition} as unknown as WorkbookCommand)).toMatchObject({status: "rejected"});
    expect(runtime.read().state).toBe(before);
  }
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "pivot.create", name: "Empty", sheetId: "sheet-1", anchor: {row: 0, col: 0}, source: {...source(), dataRange: null}, definition},
    {kind: "sheet.delete", sheetId: "sheet-1"},
  ]})).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(before);
});
