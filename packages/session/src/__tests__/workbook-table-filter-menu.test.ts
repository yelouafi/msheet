import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookTableFilterMenuReadModel, createWorkbookTableFilterConditionCommand, createWorkbookTableFilterSelectionCommand} from "../workbook-table-filter-menu";
import {getWorkbookTableFilterHeadersReadModel} from "../workbook-table-filter";
const sheetId = "sheet-1";

it("reopens day-zero date conditions as entry text despite ambiguous display labels", async () => {
  const session = createWorkbookSession({rows: 10, cols: 2, settings: {locale: "en-US", dateOrderPreference: "mdy"}}, error => {throw error;});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 1, col: 0, input: "0"}, {row: 2, col: 0, input: "0.25"},
    ]});
    await session.execute({kind: "cells.format", sheetId, writes: [
      {row: 1, col: 0, format: {displayFormat: "m/d/yyyy"}},
      {row: 2, col: 0, format: {displayFormat: "m/d/yyyy"}},
    ]});
    await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 0}});
    const headers = getWorkbookTableFilterHeadersReadModel(session.snapshot());
    expect(headers).toHaveLength(1);
    const {tableId, columnId} = headers[0];
    const read = () => getWorkbookTableFilterMenuReadModel(session.snapshot(), tableId, columnId);
    const model = read();
    expect(model.status).toBe("available"); if (model.status !== "available") throw Error("Missing menu");
    expect(model.columnValueType).toBe("date");
    expect(model.options.map(({label, count, criterion}) => ({label, count, criterion}))).toEqual([
      {label: "1/0/1900", count: 1, criterion: {type: "equals", value: 0}},
      {label: "1/0/1900", count: 1, criterion: {type: "equals", value: 0.25}},
    ]);
    const command = createWorkbookTableFilterConditionCommand(model, {
      firstCondition: {operator: "dateEquals", value: "12/31/1899"},
      secondCondition: {operator: "chooseOne", value: ""}, relation: "and",
    });
    expect(command).toMatchObject({criterion: {type: "dateEquals", value: 0}});
    expect((await session.execute(command!)).status).toBe("committed");
    const applied = session.snapshot(), reopened = read();
    expect(reopened.status).toBe("available"); if (reopened.status !== "available") throw Error("Missing menu");
    expect(reopened.conditions).toMatchObject({initialMode: "conditions", firstCondition: {operator: "dateEquals", value: "12/31/1899"}});
    expect(reopened.header.criterion).toEqual({type: "dateEquals", value: 0});
    expect(applied.workbook.sheet(sheetId).filteredRows).toEqual({});
    const resubmission = createWorkbookTableFilterConditionCommand(reopened, reopened.conditions);
    expect(resubmission).toEqual(command);
    expect((await session.execute(resubmission!)).status).toBe("unchanged");
    expect(session.snapshot().workbook).toBe(applied.workbook);
    expect(session.snapshot().history).toEqual(applied.history);
    expect(read()).toEqual(reopened);
  } finally {session.dispose();}
});

it("groups formatted, calculated, boolean, text and error values and counts blank data rows only", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 1, col: 0, input: "1.5"}, {row: 2, col: 0, input: "=1+0.5"}, {row: 3, col: 0, input: "TRUE"},
    {row: 4, col: 0, input: "Alpha"}, {row: 5, col: 0, input: "alpha"}, {row: 6, col: 0, input: "=1/0"}, {row: 7, col: 0, input: '=\"\"'},
  ]});
  await session.execute({kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {displayFormat: "0.00"}}]});
  await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 10, col: 0}});
  const header = getWorkbookTableFilterHeadersReadModel(session.snapshot())[0];
  await session.execute({kind: "table.setTotalsVisible", tableId: header.tableId, visible: true});
  const before = session.snapshot(), model = getWorkbookTableFilterMenuReadModel(before, header.tableId, header.columnId);
  expect(model.status).toBe("available"); if (model.status !== "available") throw new Error("Missing menu");
  expect(model.options.map(option => option.count).reduce((a, b) => a + b, 0)).toBe(10);
  expect(model.options.find(option => option.criterion.type === "blank")).toMatchObject({label: "", count: 4, selected: true});
  expect(model.options.find(option => option.label === "1.50")).toMatchObject({count: 2, criterion: {type: "equals", value: 1.5}});
  expect(model.options.find(option => option.label === "Alpha")?.count).toBe(2);
  expect(model.options.find(option => option.label === "#DIV/0!" )?.criterion).toEqual({type: "equals", value: "#DIV/0!"});
  const alpha = model.options.find(option => option.label === "Alpha")!;
  const command = createWorkbookTableFilterSelectionCommand(model, [alpha.key])!;
  expect((await session.execute(command)).status).toBe("committed");
  const filtered = getWorkbookTableFilterMenuReadModel(session.snapshot(), header.tableId, header.columnId);
  expect(filtered.status).toBe("available"); if (filtered.status !== "available") throw new Error("Missing filtered menu");
  expect(filtered.options).toHaveLength(model.options.length);
  expect(filtered.options.map(option => [option.label, option.count])).toEqual(model.options.map(option => [option.label, option.count]));
  expect(filtered.options.filter(option => option.selected).map(option => option.key)).toEqual([alpha.key]);
  expect(getWorkbookTableFilterMenuReadModel(before, header.tableId, header.columnId)).toEqual(model);
  expect(createWorkbookTableFilterSelectionCommand(filtered, ["missing"])).toBeNull();
  await session.execute(createWorkbookTableFilterSelectionCommand(filtered, filtered.options.map(option => option.key))!);
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({});
  session.dispose();
});

it("supports sparse large tables, empty selection and unavailable targets without publishing reads", async () => {
  const session = createWorkbookSession({rows: 100_000, cols: 2}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "x"}]});
  expect((await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 99_999, col: 0}})).status).toBe("committed");
  const header = getWorkbookTableFilterHeadersReadModel(session.snapshot())[0], before = session.snapshot();
  const model = getWorkbookTableFilterMenuReadModel(before, header.tableId, header.columnId);
  expect(model.status).toBe("available"); if (model.status !== "available") throw new Error("Missing sparse menu");
  expect(model.options.at(-1)).toMatchObject({count: 99_998, criterion: {type: "blank"}});
  expect(createWorkbookTableFilterSelectionCommand(model, [])).toMatchObject({criterion: {type: "oneOf", values: [], includeBlank: false}});
  expect(session.snapshot()).toBe(before);
  expect(getWorkbookTableFilterMenuReadModel(before, "missing", header.columnId)).toEqual({status: "unavailable"});
  session.beginEdit("draft");
  expect(createWorkbookTableFilterSelectionCommand(getWorkbookTableFilterMenuReadModel(session.snapshot(), header.tableId, header.columnId), [])).toBeNull();
  session.dispose();
});

it("reports query limits without returning a partial value list", async () => {
  const session = createWorkbookSession({rows: 20, cols: 2, calculationLimits: {maxArrayCells: 2}}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "a"}, {row: 2, col: 0, input: "b"}, {row: 3, col: 0, input: "c"}]});
  expect((await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 0}})).status).toBe("committed");
  const header = getWorkbookTableFilterHeadersReadModel(session.snapshot())[0], before = session.snapshot();
  expect(getWorkbookTableFilterMenuReadModel(before, header.tableId, header.columnId)).toEqual({status: "calculationLimit"});
  expect(session.snapshot()).toBe(before); session.dispose();
});


it("parses numeric compound conditions, rejects incomplete drafts and restores captured conditions", async () => {
  const session = createWorkbookSession({rows: 20, cols: 2}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [1, 3, 7].map((value, index) => ({row: index + 1, col: 0, input: String(value)}))});
  await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 0}});
  const header = getWorkbookTableFilterHeadersReadModel(session.snapshot())[0];
  const read = () => getWorkbookTableFilterMenuReadModel(session.snapshot(), header.tableId, header.columnId);
  const model = read(); if (model.status !== "available") throw new Error("Missing menu");
  expect(model.columnValueType).toBe("number");
  const draft = {firstCondition: {operator: "greaterThan" as const, value: "2"}, secondCondition: {operator: "lessThan" as const, value: "5"}, relation: "and" as const};
  expect(createWorkbookTableFilterConditionCommand(model, {...draft, secondCondition: {...draft.secondCondition, value: "bad"}})).toBeNull();
  expect(createWorkbookTableFilterConditionCommand(model, {...draft, firstCondition: {operator: "contains", value: "3"}})).toBeNull();
  expect(createWorkbookTableFilterConditionCommand(model, {...draft, firstCondition: {operator: "chooseOne", value: ""}})).toBeNull();
  const before = session.snapshot().workbook;
  await session.execute(createWorkbookTableFilterConditionCommand(model, draft)!);
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({1: true, 3: true});
  const reopened = read(); if (reopened.status !== "available") throw new Error("Missing menu");
  expect(reopened.conditions).toMatchObject({...draft, initialMode: "conditions"});
  expect(model.conditions.initialMode).toBe("values");
  await session.undo(); expect(session.snapshot().workbook.sheet(sheetId)).toEqual(before.sheet(sheetId));
  expect(session.snapshot().workbook.tables).toEqual(before.tables);
  await session.execute(createWorkbookTableFilterConditionCommand(model, {...draft, relation: "or"})!);
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({});
  session.dispose();
});

it("offers text and boolean conditions and handles blank operands without interpreting UI language", async () => {
  for (const input of ["Alpha", "TRUE"]) {
    const session = createWorkbookSession({rows: 10, cols: 2}, () => {});
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input}]});
    await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 0}});
    const header = getWorkbookTableFilterHeadersReadModel(session.snapshot())[0];
    const model = getWorkbookTableFilterMenuReadModel(session.snapshot(), header.tableId, header.columnId);
    if (model.status !== "available") throw new Error("Missing menu");
    expect(model.columnValueType).toBe(input === "TRUE" ? "boolean" : "text");
    const blank = createWorkbookTableFilterConditionCommand(model, {firstCondition: {operator: "blank", value: "ignored"}, secondCondition: {operator: "chooseOne", value: ""}, relation: "and"});
    await session.execute(blank!); expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({1: true});
    session.dispose();
  }
});


it("uses captured locale settings for decimal and date condition operands", async () => {
  for (const date of [false, true]) {
    const session = createWorkbookSession({rows: 10, cols: 2}, () => {});
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: date ? "2024-02-01" : "1.5"}, {row: 2, col: 0, input: date ? "2024-03-01" : "2.5"}]});
    await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", dateOrderPreference: "dmy", decimalSeparator: ",", thousandsSeparator: " "}});
    await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 0}});
    const header = getWorkbookTableFilterHeadersReadModel(session.snapshot())[0];
    const model = getWorkbookTableFilterMenuReadModel(session.snapshot(), header.tableId, header.columnId);
    if (model.status !== "available") throw new Error("Missing menu");
    expect(model.columnValueType).toBe(date ? "date" : "number");
    const command = createWorkbookTableFilterConditionCommand(model, {firstCondition: {operator: date ? "dateBefore" : "lessThan", value: date ? "15/02/2024" : "2,0"}, secondCondition: {operator: "chooseOne", value: ""}, relation: "and"});
    expect(command).not.toBeNull();
    await session.execute(command!);
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true});
    const reopened = getWorkbookTableFilterMenuReadModel(session.snapshot(), header.tableId, header.columnId);
    if (reopened.status !== "available") throw new Error("Missing menu");
    expect(createWorkbookTableFilterConditionCommand(reopened, reopened.conditions)).toEqual(command);
    session.dispose();
  }
});


it("does not create a filter or history entry when clearing an already unfiltered table column", async () => {
  const session = createWorkbookSession({rows: 10, cols: 2}, () => {});
  await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  const header = getWorkbookTableFilterHeadersReadModel(session.snapshot())[0], before = session.snapshot();
  expect((await session.execute(header.clearCommand)).status).toBe("unchanged");
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth);
  session.dispose();
});
