import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookTableFilterHeadersReadModel} from "../workbook-table-filter";
import {createWorkbookTableFilterSelectionCommand, getWorkbookTableFilterMenuReadModel} from "../workbook-table-filter-menu";
import {inferFilterTypeFromCriterion} from "../filter-menu";
import type {WorksheetFilterCriterion} from "@msheet/core/types";

const sheetId = "sheet-1";
const groups: WorksheetFilterCriterion = {type: "oneOf", values: [], dateGroups: [{grouping: "month", year: 2024, month: 3}]};
async function fixture(inputs: string[], criterion: WorksheetFilterCriterion) {
  const session = createWorkbookSession({rows: 10, cols: 2}, error => {throw error;});
  expect((await session.execute({kind: "cells.write", sheetId, writes: inputs.map((input, index) => ({row: index + 1, col: 0, input}))})).status).toBe("committed");
  expect((await session.execute({kind: "cells.formatRanges", sheetId,
    ranges: [{start: {row: 0, col: 0}, end: {row: 1048575, col: 0}}], format: {displayFormat: "m/d/yyyy"}})).status).toBe("committed");
  expect((await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: inputs.length, col: 0}})).status).toBe("committed");
  const headers = getWorkbookTableFilterHeadersReadModel(session.snapshot());
  expect(headers).toHaveLength(1);
  const {tableId, columnId} = headers[0];
  expect((await session.execute({...headers[0].clearCommand, criterion})).status).toBe("committed");
  const read = () => {
    const model = getWorkbookTableFilterMenuReadModel(session.snapshot(), tableId, columnId);
    if (model.status !== "available") throw Error("Missing menu");
    return model;
  };
  return {session, read};
}

it("group-selected options use the effective temporal kind, plus exact values and blanks", async () => {
  const mixed: WorksheetFilterCriterion = {...groups, values: ["literal"], includeBlank: true} as WorksheetFilterCriterion;
  const {session, read} = await fixture(["45366", "45367.5", "45368", "45369", "literal", ""], mixed);
  try {
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      {row: 3, col: 0, format: {displayFormat: "General"}}, {row: 4, col: 0, format: {displayFormat: "[h]:mm"}},
      {row: 2, col: 0, format: {displayFormat: "m/d/yyyy h:mm"}},
    ]})).status).toBe("committed");
    const model = read();
    expect(model.columnValueType).toBe("date");
    expect(inferFilterTypeFromCriterion(groups)).toBe("date");
    expect(model.options).toHaveLength(6);
    expect(model.options.filter(option => option.selected).map(option => option.criterion)).toEqual([
      {type: "equals", value: 45366}, {type: "equals", value: 45367.5}, {type: "equals", value: "literal"}, {type: "blank"},
    ]);
    const command = createWorkbookTableFilterSelectionCommand(model, model.options.filter(option => option.selected).map(option => option.key));
    expect(command).toMatchObject({criterion: mixed});
    expect((await session.execute(command!)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({3: true, 4: true});
  } finally {session.dispose();}
});

it("unchanged apply with all options selected retains groups before the all-selected clear rule", async () => {
  const {session, read} = await fixture(["45366", "45367"], groups);
  try {
    const model = read(), before = session.snapshot();
    expect(model.options.map(option => option.selected)).toEqual([true, true]);
    const command = createWorkbookTableFilterSelectionCommand(model, model.options.map(option => option.key));
    expect(command).toMatchObject({criterion: groups});
    expect((await session.execute(command!)).status).toBe("unchanged");
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toEqual(before.history);
    expect(read().header.criterion).toEqual(groups);
  } finally {session.dispose();}
});

it("changed group selection becomes a plain oneOf of exact values", async () => {
  const {session, read} = await fixture(["45366", "45367", "45397"], groups);
  try {
    const model = read();
    expect(model.options.map(option => option.selected)).toEqual([true, true, false]);
    const command = createWorkbookTableFilterSelectionCommand(model, [model.options[1].key]);
    expect(command).toMatchObject({criterion: {type: "oneOf", values: [45367], includeBlank: false}});
    expect(command).not.toHaveProperty("criterion.dateGroups");
    expect((await session.execute(command!)).status).toBe("committed");
    expect(read().header.criterion).toEqual({type: "oneOf", values: [45367], includeBlank: false});
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({1: true, 3: true});
  } finally {session.dispose();}
});

it("unchanged plain oneOf still clears when all options are selected", async () => {
  const {session, read} = await fixture(["45366", "45367"], {type: "oneOf", values: [45366, 45367]});
  try {
    const model = read();
    expect(model.options.map(option => option.selected)).toEqual([true, true]);
    const command = createWorkbookTableFilterSelectionCommand(model, model.options.map(option => option.key));
    expect(command).toMatchObject({criterion: null});
    expect((await session.execute(command!)).status).toBe("committed");
    expect(read().header.criterion).toBeNull();
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({});
  } finally {session.dispose();}
});


it.each([
  {dateRow: 1, grouped: true}, {dateRow: 2, grouped: true},
  {dateRow: 1, grouped: false}, {dateRow: 2, grouped: false},
])("equal serials keep date and General options distinct with date row $dateRow and grouped=$grouped", async ({dateRow, grouped}) => {
  const {session, read} = await fixture(["45366", "45366"], grouped ? groups : {type: "oneOf", values: [45366]});
  try {
    const generalRow = dateRow === 1 ? 2 : 1;
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      {row: generalRow, col: 0, format: {displayFormat: "General"}},
    ]})).status).toBe("committed");
    const model = read();
    expect(model.options).toHaveLength(2);
    expect(new Set(model.options.map(option => option.key)).size).toBe(2);
    expect(model.options.map(({label, count, criterion, selected}) => ({label, count, criterion, selected}))).toEqual([
      {label: "3/15/2024", count: 1, criterion: {type: "equals", value: 45366}, selected: true},
      {label: "45366", count: 1, criterion: {type: "equals", value: 45366}, selected: !grouped},
    ]);
  } finally {session.dispose();}
});

it("date-group option classification ignores opposite conditional formats", async () => {
  const {session, read} = await fixture(["45366", "45366"], groups);
  try {
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      {row: 1, col: 0, format: {displayFormat: "General"}},
    ]})).status).toBe("committed");
    for (const [row, displayFormat] of [[1, "m/d/yyyy"], [2, "General"]] as const)
      expect((await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
        ranges: [{start: {row, col: 0}, end: {row, col: 0}}], condition: {type: "formula", formula: "=TRUE"}, format: {displayFormat},
      }})).status).toBe("committed");
    const model = read();
    expect(model.options).toHaveLength(2);
    expect(model.options.map(({label, selected}) => ({label, selected}))).toEqual([
      {label: "3/15/2024", selected: false}, {label: "45366", selected: true},
    ]);
  } finally {session.dispose();}
});
