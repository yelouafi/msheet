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

it("changed group selection becomes exact day groups", async () => {
  const {session, read} = await fixture(["45366", "45367", "45397"], groups);
  try {
    const model = read();
    expect(model.options.map(option => option.selected)).toEqual([true, true, false]);
    const command = createWorkbookTableFilterSelectionCommand(model, [model.options[1].key]);
    expect(command).toMatchObject({criterion: {type: "oneOf", values: [], includeBlank: false, dateGroups: [{grouping: "day", year: 2024, month: 3, day: 16}]}});
    expect((await session.execute(command!)).status).toBe("committed");
    expect(read().header.criterion).toEqual({type: "oneOf", values: [], includeBlank: false, dateGroups: [{grouping: "day", year: 2024, month: 3, day: 16}]});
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


it("values-plus-groups keeps an unmatched date unselected and unchanged apply preserves the criterion", async () => {
  const mixed: WorksheetFilterCriterion = {type: "oneOf", values: [45366], dateGroups: [{grouping: "year", year: 2025}]};
  const {session, read} = await fixture(["45366", "45366", "45658"], mixed);
  try {
    expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 0, format: {displayFormat: "General"}}]})).status).toBe("committed");
    expect((await session.execute({kind: "filter.reapply", target: {kind: "table", sheetId, tableId: "table-1"}})).status).toBe("committed");
    const model = read();
    expect(model.options.map(({label, selected}) => ({label, selected}))).toEqual([
      {label: "1/1/2025", selected: true}, {label: "3/15/2024", selected: false}, {label: "45366", selected: true},
    ]);
    const command = createWorkbookTableFilterSelectionCommand(model, model.options.filter(option => option.selected).map(option => option.key));
    expect(command).toMatchObject({criterion: mixed});
    expect((await session.execute(command!)).status).toBe("unchanged");
    expect(read().header.criterion).toEqual(mixed);
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({1: true});
  } finally {session.dispose();}
});

it.each([true, false])("changed mixed selections agree with visible rows, date selected=%s", async dateSelected => {
  const mixed: WorksheetFilterCriterion = {type: "oneOf", values: [45366, "literal"],
    dateGroups: [{grouping: "year", year: dateSelected ? 2024 : 2025}]};
  const {session, read} = await fixture(["45366", "45366", "45658", "literal"], mixed);
  try {
    expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 0, format: {displayFormat: "General"}}]})).status).toBe("committed");
    const model = read();
    expect(model.options).toHaveLength(4);
    // Change only the unrelated text option, retaining a selected date group in both directions.
    const keys = model.options.filter(option => option.selected && option.criterion.type === "equals" && option.criterion.value !== "literal").map(option => option.key);
    expect((await session.execute(createWorkbookTableFilterSelectionCommand(model, keys)!)).status).toBe("committed");
    expect(read().options.map(option => option.selected)).toEqual(dateSelected ? [false, true, true, false] : [true, false, true, false]);
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual(dateSelected ? {3: true, 4: true} : {1: true, 4: true});
    // Reverse the date/General states while keeping a date selected.
    const next = read();
    const reversedKeys = next.options.filter(option => option.criterion.type === "equals" && option.criterion.value === (dateSelected ? 45658 : 45366)
      && option.label !== "45366").map(option => option.key);
    expect((await session.execute(createWorkbookTableFilterSelectionCommand(next, reversedKeys)!)).status).toBe("committed");
    expect(read().options.map(option => option.selected)).toEqual(dateSelected ? [true, false, false, false] : [false, true, false, false]);
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual(dateSelected ? {1: true, 2: true, 4: true} : {2: true, 3: true, 4: true});
  } finally {session.dispose();}
});

it("only date unchecked emits plain oneOf and retains the documented shared-serial limitation", async () => {
  const {session, read} = await fixture(["45366", "45366"], {type: "oneOf", values: [45366]});
  try {
    expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 0, format: {displayFormat: "General"}}]})).status).toBe("committed");
    const model = read();
    expect(model.options).toHaveLength(2);
    const command = createWorkbookTableFilterSelectionCommand(model, [model.options[1].key]);
    expect(command).toMatchObject({criterion: {type: "oneOf", values: [45366], includeBlank: false}});
    expect(command).not.toHaveProperty("criterion.dateGroups");
    expect((await session.execute(command!)).status).toBe("committed");
    // With no groups the date cell sharing the selected General serial stays visible (R1).
    expect(read().options.map(option => option.selected)).toEqual([true, true]);
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({});
  } finally {session.dispose();}
});

it("a date-time selected alone encodes one exact second rather than the whole day", async () => {
  const {session, read} = await fixture(["45366.5", "45366.50001157408", "45366"], groups);
  try {
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      {row: 1, col: 0, format: {displayFormat: "m/d/yyyy h:mm:ss"}},
      {row: 2, col: 0, format: {displayFormat: "m/d/yyyy h:mm:ss"}},
    ]})).status).toBe("committed");
    const model = read();
    expect(model.options).toHaveLength(3);
    const command = createWorkbookTableFilterSelectionCommand(model, model.options.filter(option => option.criterion.type === "equals" && option.criterion.value === 45366.5).map(option => option.key));
    expect(command).toMatchObject({criterion: {type: "oneOf", values: [], includeBlank: false,
      dateGroups: [{grouping: "second", year: 2024, month: 3, day: 15, hour: 12, minute: 0, second: 0}]}});
    expect((await session.execute(command!)).status).toBe("committed");
    expect(read().options.map(option => option.selected)).toEqual([false, true, false]);
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true, 3: true});
  } finally {session.dispose();}
});


it("date groups dedupe rounded days and seconds in option order with values and blank inclusion", async () => {
  const {session, read} = await fixture(["45366", "45366.000001", "45366.5", "45366.500001", "45367.999999", "literal", "", "45397"], groups);
  try {
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      {row: 3, col: 0, format: {displayFormat: "m/d/yyyy h:mm:ss"}},
      {row: 4, col: 0, format: {displayFormat: "m/d/yyyy h:mm:ss"}},
    ]})).status).toBe("committed");
    const model = read();
    expect(model.options).toHaveLength(6);
    const keys = model.options.filter(option => option.criterion.type !== "equals" || option.criterion.value !== 45397).map(option => option.key);
    const command = createWorkbookTableFilterSelectionCommand(model, keys);
    expect(command).toMatchObject({criterion: {type: "oneOf", values: ["literal"], includeBlank: true, dateGroups: [
      {grouping: "day", year: 2024, month: 3, day: 15},
      {grouping: "day", year: 2024, month: 3, day: 17},
    ]}});
    expect((await session.execute(command!)).status).toBe("committed");
    expect(read().options.map(option => option.selected)).toEqual([true, true, true, false, true, true]);
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({8: true});
  } finally {session.dispose();}
});

it.each([
  {input: "-1", value: -1}, {input: "2958466", value: 2958466},
  {input: "0", value: 0}, {input: "2958465.999999", value: 2958465.999999},
])("ungroupable date serial $input remains an exact value", async ({input, value}) => {
  const {session, read} = await fixture([input, "45366"], groups);
  try {
    const model = read();
    expect(model.options).toHaveLength(2);
    const command = createWorkbookTableFilterSelectionCommand(model, model.options.filter(option => option.criterion.type === "equals" && option.criterion.value !== 45366).map(option => option.key));
    expect(command).toMatchObject({criterion: {type: "oneOf", values: [value], includeBlank: false}});
    expect(command).not.toHaveProperty("criterion.dateGroups");
    expect((await session.execute(command!)).status).toBe("committed");
    expect(read().options.filter(option => option.selected)).toHaveLength(1);
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true});
  } finally {session.dispose();}
});

async function applySelection(f: Awaited<ReturnType<typeof fixture>>, values: number[]) {
  const model = f.read();
  const keys = model.options.filter(option => option.criterion.type === "equals" && values.includes(option.criterion.value as number)).map(option => option.key);
  const command = createWorkbookTableFilterSelectionCommand(model, keys);
  expect(command).not.toBeNull();
  expect((await f.session.execute(command!)).status).toBe("committed");
  const refreshed = f.read();
  expect(refreshed.options).toHaveLength(model.options.length);
  expect(refreshed.options.map(option => ({key: option.key, selected: option.selected})))
    .toEqual(model.options.map(option => ({key: option.key, selected: keys.includes(option.key)})));
  return refreshed.header.criterion;
}

it("midnight beside unchecked noon encodes a second and refresh preserves every checkbox", async () => {
  const f = await fixture(["45366", "45366.5", "45367"], groups);
  try {
    expect(f.read().options).toHaveLength(3);
    expect(await applySelection(f, [45366])).toEqual({type: "oneOf", values: [], includeBlank: false,
      dateGroups: [{grouping: "second", year: 2024, month: 3, day: 15, hour: 0, minute: 0, second: 0}]});
    expect(f.session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true, 3: true});
    expect(f.read().options.map(option => option.selected)).toEqual([true, false, false]);
  } finally {f.session.dispose();}
});

it("date and date-time timestamps rounding to one second share one option", async () => {
  const f = await fixture(["45366.5", "45366.500001", "45367"], groups);
  try {
    expect((await f.session.execute({kind: "cells.format", sheetId, writes: [
      {row: 2, col: 0, format: {displayFormat: "m/d/yyyy h:mm:ss"}},
    ]})).status).toBe("committed");
    expect(f.read().options.map(({count, criterion}) => ({count, criterion}))).toEqual([
      {count: 2, criterion: {type: "equals", value: 45366.5}}, {count: 1, criterion: {type: "equals", value: 45367}},
    ]);
    expect(await applySelection(f, [45366.5])).toEqual({type: "oneOf", values: [], includeBlank: false,
      dateGroups: [{grouping: "day", year: 2024, month: 3, day: 15}]});
    expect(f.session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({3: true});
  } finally {f.session.dispose();}
});

it("selecting every date option of a day emits one day group", async () => {
  const f = await fixture(["45366", "45366.5", "45367"], groups);
  try {
    expect(f.read().options).toHaveLength(3);
    expect(await applySelection(f, [45366, 45366.5])).toEqual({type: "oneOf", values: [], includeBlank: false,
      dateGroups: [{grouping: "day", year: 2024, month: 3, day: 15}]});
    expect(f.session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({3: true});
  } finally {f.session.dispose();}
});

it.each([
  {input: "-1", values: [45366, -1]}, {input: "0", values: [0, 45366]},
  {input: "2958466", values: [2958466, 45366]}, {input: "2958465.999999", values: [2958465.999999, 45366]},
])("selected ungroupable date $input beside a groupable date falls back to plain values", async ({input, values}) => {
  const f = await fixture([input, "45366", "45367"], groups);
  try {
    expect(f.read().options).toHaveLength(3);
    const criterion = await applySelection(f, values);
    expect(criterion).toEqual({type: "oneOf", values, includeBlank: false});
    expect(criterion).not.toHaveProperty("dateGroups");
    expect(f.session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({3: true});
  } finally {f.session.dispose();}
});

it("second groups preserve 12:34:56 and hide the adjacent unchecked second", async () => {
  const f = await fixture(["45366.52425925926", "45366.52427083333", "45367"], groups);
  try {
    expect(f.read().options).toHaveLength(3);
    expect(await applySelection(f, [45366.52425925926])).toEqual({type: "oneOf", values: [], includeBlank: false,
      dateGroups: [{grouping: "second", year: 2024, month: 3, day: 15, hour: 12, minute: 34, second: 56}]});
    expect(f.session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true, 3: true});
  } finally {f.session.dispose();}
});

it("stored date group order follows options rather than chronological order", async () => {
  const f = await fixture(["45366", "45658", "45397"], groups);
  try {
    expect(f.read().options.map(option => option.label)).toEqual(["1/1/2025", "3/15/2024", "4/15/2024"]);
    expect(await applySelection(f, [45366, 45658])).toEqual({type: "oneOf", values: [], includeBlank: false, dateGroups: [
      {grouping: "day", year: 2025, month: 1, day: 1}, {grouping: "day", year: 2024, month: 3, day: 15},
    ]});
    expect(f.session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({3: true});
  } finally {f.session.dispose();}
});

it("select all after changing a grouped selection clears the criterion and shows every body row", async () => {
  const f = await fixture(["45366", "45397", "literal", ""], groups);
  try {
    expect(f.read().options.map(option => option.selected)).toEqual([true, false, false, false]);
    const model = f.read();
    expect(model.options).toHaveLength(4);
    const command = createWorkbookTableFilterSelectionCommand(model, model.options.map(option => option.key));
    expect(command).toMatchObject({criterion: null});
    expect((await f.session.execute(command!)).status).toBe("committed");
    expect(f.read().header.criterion).toBeNull();
    expect(f.read().options.map(option => option.selected)).toEqual([true, true, true, true]);
    expect(f.session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({});
  } finally {f.session.dispose();}
});


it("ungroupable fallback preserves every source serial of a merged date option", async () => {
  const f = await fixture(["-1", "45366", "45366.000001", "45367"], groups);
  try {
    expect(f.read().options).toHaveLength(3);
    expect(await applySelection(f, [-1, 45366])).toEqual({type: "oneOf", values: [45366, 45366.000001, -1], includeBlank: false});
    expect(f.session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({4: true});
  } finally {f.session.dispose();}
});
