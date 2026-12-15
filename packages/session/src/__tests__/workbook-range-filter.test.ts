import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookRangeFilterHeadersReadModel} from "../workbook-range-filter";

async function setup() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Name"}, {row: 0, col: 1, input: "Value"},
    {row: 1, col: 0, input: "b"}, {row: 1, col: 1, input: "2"},
    {row: 2, col: 0, input: "a"}, {row: 2, col: 1, input: "1"},
    {row: 3, col: 0, input: "TOTAL"}, {row: 3, col: 1, input: "0"},
  ]});
  await session.execute({kind: "filter.set", target: {kind: "range", sheetId, filterId: "f"},
    range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, hasHeaders: true, hasTotals: true,
    criteria: {1: {type: "greaterThan", value: 0}}});
  return {session, sheetId};
}

it("filters one range column while retaining other criteria and undo state", async () => {
  const {session, sheetId} = await setup(), before = session.snapshot().workbook.document();
  const [a] = getWorkbookRangeFilterHeadersReadModel(session.snapshot());
  expect((await session.execute({...a.clearCommand, criterion: {type: "equals", value: "a"}})).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({1: true});
  expect(session.snapshot().workbook.sheet(sheetId).filters?.f.criteria).toEqual({
    0: {type: "equals", value: "a"}, 1: {type: "greaterThan", value: 0}});
  await session.execute(getWorkbookRangeFilterHeadersReadModel(session.snapshot())[0].clearCommand);
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({});
  await session.undo(); await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before);
  session.dispose();
});

it("sorts the data body only, preserves totals, and records the range sort", async () => {
  const {session, sheetId} = await setup();
  const [, b] = getWorkbookRangeFilterHeadersReadModel(session.snapshot());
  expect((await session.execute(b.sortOptions[0].command)).status).toBe("committed");
  expect([0, 1, 2, 3].map(row => session.snapshot().workbook.cell(sheetId, {row, col: 0})?.value)).toEqual(["Name", "a", "b", "TOTAL"]);
  expect(session.snapshot().workbook.sheet(sheetId).filters?.f.sort).toEqual({kind: "value", col: 1, order: "asc"});
  await session.undo();
  expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 0})?.value).toBe("b");
  session.dispose();
});

it("rejects stale range coordinates after an earlier queued structural edit without publishing", async () => {
  const {session, sheetId} = await setup(), [a] = getWorkbookRangeFilterHeadersReadModel(session.snapshot());
  const insertion = session.execute({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "insert", index: 0, count: 1});
  const pending = session.execute(a.sortOptions[0].command);
  expect((await insertion).status).toBe("committed");
  const before = session.snapshot();
  expect(await pending).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(session.snapshot()).toBe(before);
  const headers = getWorkbookRangeFilterHeadersReadModel(before);
  expect(headers[0].cell.col).toBe(1);
  expect((await session.execute(headers[0].sortOptions[0].command)).status).toBe("committed");
  session.dispose();
});

it("owns criterion arrays and disables range headers while editing", async () => {
  const {session, sheetId} = await setup(), [a] = getWorkbookRangeFilterHeadersReadModel(session.snapshot());
  const criterion = {type: "oneOf" as const, values: ["a"]};
  const pending = session.execute({...a.clearCommand, criterion}); criterion.values.push("b");
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(sheetId).filters?.f.criteria[0]).toEqual({type: "oneOf", values: ["a"]});
  session.beginEdit("draft");
  expect(getWorkbookRangeFilterHeadersReadModel(session.snapshot())).toHaveLength(2);
  expect(getWorkbookRangeFilterHeadersReadModel(session.snapshot()).every(header => !header.enabled)).toBe(true);
  session.dispose();
});

it("shares sparse values and localized condition parsing with range menus, excluding totals", async () => {
  const {getWorkbookFilterMenuReadModel, createWorkbookTableFilterSelectionCommand, createWorkbookTableFilterConditionCommand} = await import("../workbook-table-filter-menu");
  const {session, sheetId} = await setup();
  const target = {kind: "range" as const, sheetId, filterId: "f", col: 1};
  const model = getWorkbookFilterMenuReadModel(session.snapshot(), target);
  expect(model.status).toBe("available"); if (model.status !== "available") throw Error("Missing menu");
  expect(model.options.map(option => option.label)).toEqual(["1", "2"]);
  const command = createWorkbookTableFilterSelectionCommand(model, [model.options[0].key]);
  expect(command?.kind).toBe("session.setRangeColumnFilter");
  expect((await session.execute(command!)).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({1: true});
  const fresh = getWorkbookFilterMenuReadModel(session.snapshot(), target);
  const condition = createWorkbookTableFilterConditionCommand(fresh, {firstCondition: {operator: "greaterThan", value: "1"}, secondCondition: {operator: "chooseOne", value: ""}, relation: "and"});
  expect((await session.execute(condition!)).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true});
  session.dispose();
});

it("filter-header sort moves A1:B5 body values while preserving distinct validation and exact history", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    expect((await session.execute({kind: "cells.write", sheetId, writes: [
      ["Name", "Key"], ["d", "4"], ["c", "3"], ["b", "2"], ["a", "1"],
    ].flatMap((cells, row) => cells.map((input, col) => ({row, col, input})))})).status).toBe("committed");
    expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId, filterId: "f"},
      range: {start: {row: 0, col: 0}, end: {row: 4, col: 1}}, hasHeaders: true, criteria: {}})).status).toBe("committed");
    expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
      condition: {kind: "list", source: {kind: "literal", values: ["x", "y"]}}, allowBlank: false, invalidBehavior: "reject",
    }})).status).toBe("committed");
    expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 3, col: 0}, end: {row: 3, col: 0}}],
      condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "literal", value: 0}}, allowBlank: false, invalidBehavior: "reject",
    }})).status).toBe("committed");
    const before = session.snapshot().workbook.document(), rules = before.sheets[sheetId].dataValidationRules, bytes = JSON.stringify(rules);
    expect(rules).toHaveLength(2);
    const headers = getWorkbookRangeFilterHeadersReadModel(session.snapshot());
    expect(headers).toHaveLength(2);
    expect(headers[1].sortOptions).toHaveLength(2);
    expect((await session.execute(headers[1].sortOptions[0].command)).status).toBe("committed");
    const after = session.snapshot().workbook.document();
    expect([0, 1, 2, 3, 4].map(row => [0, 1].map(col => session.snapshot().workbook.cell(sheetId, {row, col})?.value))).toEqual([
      ["Name", "Key"], ["a", {kind: "number", value: 1}], ["b", {kind: "number", value: 2}],
      ["c", {kind: "number", value: 3}], ["d", {kind: "number", value: 4}],
    ]);
    expect(after.sheets[sheetId].filters?.f.sort).toEqual({kind: "value", col: 1, order: "asc"});
    expect(after.sheets[sheetId].dataValidationRules).toBe(rules);
    expect(JSON.stringify(after.sheets[sheetId].dataValidationRules)).toBe(bytes);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().workbook.document().sheets[sheetId].dataValidationRules).toBe(rules);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    expect(session.snapshot().workbook.document().sheets[sheetId].dataValidationRules).toBe(rules);
  } finally {session.dispose();}
});
