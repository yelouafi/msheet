import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";

const create = {kind: "table.create" as const, sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 0}, name: "Sales"};
const value = (runtime: WorkbookRuntime, row: number, col: number) => readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells["sheet-1"], row, col);

it("publishes a table and recovered structured references together and restores exact history", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"},
    {row: 0, col: 3, input: "=SUM(Sales[Amount])"}, {row: 1, col: 3, input: "=D1*2"},
  ]});
  const before = runtime.read().state;
  let notifications = 0;
  const observed: unknown[] = [];
  const unsubscribe = runtime.subscribe(() => {notifications++; observed.push(value(runtime, 1, 3));});
  const command = {...create, start: {...create.start}, end: {...create.end}};
  const pending = runtime.execute(command); command.end.row = 9;
  const outcome = await pending;
  expect(outcome.status).toBe("committed");
  if (outcome.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.tables["table-1"]).toMatchObject({name: "Sales", range: {end: {row: 2, col: 0}}, columns: [{name: "Amount"}]});
  expect(notifications).toBe(1);
  expect(observed).toMatchObject([{value: {value: {kind: "number", value: 20}}}]);
  unsubscribe();
  expect(before.document.tables).toEqual({});
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("creates a table-backed Pivot in the same batch, refreshes source edits, and protects its output", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  let notifications = 0; runtime.subscribe(() => notifications++);
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]},
    create,
    {kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      source: {kind: "table", tableId: "table-1", refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "column_1", caption: "Sum", summarizeBy: "sum"}]}},
  ]})).toMatchObject({status: "committed"});
  expect(notifications).toBe(1);
  const before = runtime.read().state;
  expect(await runtime.execute({...create, name: "Other", sheetId: "sheet-2"})).toMatchObject({status: "rejected", code: "tableCollision"});
  expect(runtime.read().state).toBe(before);
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "11"}]})).toMatchObject({status: "committed"});
  expect(runtime.read().state.calculation.pivots["pivot-1"]).toMatchObject({resultRevision: 2, sourceRevision: 2,
    sourceSnapshot: {records: [{column_1: {kind: "number", value: 11}}, {column_1: {kind: "number", value: 7}}]}});
});

it("reserves defined names for tables in either command order", async () => {
  const runtime = new WorkbookRuntime({}, () => {}), before = runtime.read().state;
  const name = {kind: "name.setRange" as const, sheetId: "sheet-1", name: "sALes", start: {row: 9, col: 9}};
  expect(await runtime.execute({kind: "workbook.batch", commands: [name, create]})).toMatchObject({status: "rejected", code: "invalidTableName"});
  expect(runtime.read().state).toBe(before);
  expect(await runtime.execute({kind: "workbook.batch", commands: [create, name]})).toMatchObject({status: "rejected", code: "invalidName"});
  expect(runtime.read().state).toBe(before);
});

it("normalizes reversed bounds, blank/duplicate headers and default names across a batch", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: " Item "}, {row: 0, col: 1, input: "item"}]});
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {...create, name: undefined, start: {row: 2, col: 2}, end: {row: 0, col: 0}},
    {...create, name: undefined, start: {row: 4, col: 0}, end: {row: 5, col: 0}, hasHeaders: false},
  ]})).toMatchObject({status: "committed"});
  const tables = runtime.read().state.document.tables;
  expect(tables["table-1"].columns.map(column => column.name)).toEqual(["Item", "item2", "Column3"]);
  expect(tables["table-1"].name).toBe("Table1"); expect(tables["table-2"].name).toBe("Table2");
  expect(tables["table-2"].columns[0].name).toBe("Column1");
});

it("rejects collisions and late batch failures without consuming identities", async () => {
  const runtime = new WorkbookRuntime({}, () => {}), before = runtime.read().state;
  expect(await runtime.execute({kind: "workbook.batch", commands: [create, {...create, name: "Other"}]})).toMatchObject({status: "rejected", code: "tableCollision"});
  expect(runtime.read().state).toBe(before);
  for (const command of [{...create, name: "A1"}, {...create, start: {row: -1, col: 0}}, {...create, sheetId: "missing"}]) {
    expect(await runtime.execute(command)).toMatchObject({status: "rejected"}); expect(runtime.read().state).toBe(before);
  }
  await runtime.execute(create);
  const after = runtime.read().state;
  expect(await runtime.execute({...create, name: "sAlEs", start: {row: 4, col: 0}, end: {row: 5, col: 0}})).toMatchObject({status: "rejected", code: "invalidTableName"});
  expect(runtime.read().state).toBe(after); expect(after.identities.nextTable).toBe(2);
  const limited = new WorkbookRuntime({calculationLimits: {maxMaterializedCells: 1}}, () => {}), initial = limited.read().state;
  expect(await limited.execute(create)).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(limited.read().state).toBe(initial);
});

it("prevents tables over existing spill children and later spills into empty table cells", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "={1,2}"}]});
  const before = runtime.read().state;
  expect(await runtime.execute({...create, start: {row: 0, col: 1}, end: {row: 2, col: 1}})).toMatchObject({status: "rejected", code: "tableCollision"});
  expect(runtime.read().state).toBe(before);
  await runtime.execute({...create, start: {row: 3, col: 1}, end: {row: 5, col: 1}});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 4, col: 0, input: "={1,2}"}, {row: 5, col: 1, input: "={1;2}"}]});
  expect(value(runtime, 4, 0)).toMatchObject({value: {value: {kind: "error", type: "#SPILL!"}}});
  expect(value(runtime, 5, 1)).toMatchObject({value: {value: {kind: "error", type: "#SPILL!"}}});
});
