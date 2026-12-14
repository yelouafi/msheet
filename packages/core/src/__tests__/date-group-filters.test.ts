import {expect, it} from "vitest";
import {cellKey} from "../cell-address";
import {numberBackend} from "../numeric";
import {getSerialDateParts} from "../temporal";
import type {CellValue, Worksheet, SpreadsheetTable, WorksheetFilterCriterion, WorksheetFilterDateGroup} from "../types";
import {cloneSpreadsheetTables} from "../tables";
import {evaluateWorksheetFilter, evaluateWorksheetFilterRegions, createWorksheetRangeFilterRegion, cloneFilterCriterion, cloneWorksheetFilter, getWorksheetFilterCriterionKey, matchesWorksheetFilterCriterion} from "../worksheet-filters";

const group = (dateGroup: WorksheetFilterDateGroup): WorksheetFilterCriterion => ({type: "oneOf", values: [], dateGroups: [dateGroup]});
const date = {temporalKind: "date" as const}, datetime = {temporalKind: "date-time" as const};
const value = (serial: number) => ({input: String(serial), value: numberBackend.fromNumber(serial)});

it.each([
  [{grouping: "year", year: 2024}, 45366.5, true],
  [{grouping: "year", year: 2023}, 45366.5, false],
  [{grouping: "month", year: 2024, month: 3}, 45366.5, true],
  [{grouping: "month", year: 2024, month: 4}, 45366.5, false],
  [{grouping: "day", year: 2024, month: 3, day: 15}, 45366.5, true],
  [{grouping: "day", year: 2024, month: 3, day: 16}, 45366.5, false],
  [{grouping: "hour", year: 2024, month: 3, day: 15, hour: 12}, 45366.5, true],
  [{grouping: "hour", year: 2024, month: 3, day: 15, hour: 13}, 45366.5, false],
  [{grouping: "minute", year: 2024, month: 3, day: 15, hour: 12, minute: 0}, 45366.5, true],
  [{grouping: "minute", year: 2024, month: 3, day: 15, hour: 12, minute: 1}, 45366.5, false],
  [{grouping: "second", year: 2024, month: 3, day: 15, hour: 12, minute: 0, second: 0}, 45366.5, true],
  [{grouping: "second", year: 2024, month: 3, day: 15, hour: 12, minute: 0, second: 1}, 45366.5, false],
  [{grouping: "minute", year: 2024, month: 3, day: 15, hour: 12, minute: 1}, 45366.500689814814, true],
  [{grouping: "second", year: 2024, month: 3, day: 15, hour: 12, minute: 1, second: 0}, 45366.500689814814, true],
  [{grouping: "day", year: 2024, month: 3, day: 16}, 45366.99999537037, true],
  [{grouping: "year", year: 1900}, -1, false],
  [{grouping: "year", year: 1900}, 0, true],
  [{grouping: "year", year: 1900}, 0.99999537037, true],
  [{grouping: "year", year: 1900}, 1, true],
  [{grouping: "year", year: 1900}, 0.5, true],
  [{grouping: "month", year: 1900, month: 1}, 0, true],
  [{grouping: "month", year: 1900, month: 1}, 0.5, true],
  [{grouping: "day", year: 1900, month: 1, day: 1}, 0, false],
  [{grouping: "day", year: 1900, month: 1, day: 1}, 0.5, false],
  [{grouping: "day", year: 1900, month: 1, day: 1}, 0.99999537037, true],
  [{grouping: "hour", year: 1900, month: 1, day: 1, hour: 12}, 0.5, false],
  [{grouping: "hour", year: 1900, month: 1, day: 1, hour: 12}, 1.5, true],
  [{grouping: "year", year: 1899}, -1, false],
  [{grouping: "year", year: 1899}, 0, false],
  [{grouping: "year", year: 9999}, 2958465.99999, true],
  [{grouping: "day", year: 2024, month: 3, day: 16}, 45366.9999999, true],
  [{grouping: "hour", year: 2024, month: 3, day: 15, hour: 18}, 45366.7499999, true],
  [{grouping: "day", year: 2024, month: 3, day: 15}, 45365.9999999, true],
  [{grouping: "year", year: 9999}, 2958465, true],
  [{grouping: "year", year: 9999}, 2958466, false],
] satisfies [WorksheetFilterDateGroup, number, boolean][])("matches display-rounded calendar components %j at %s → %s", (item, serial, expected) => {
  expect(matchesWorksheetFilterCriterion(value(serial), group(item), date)).toBe(expected);
  expect(matchesWorksheetFilterCriterion(value(serial), group(item), datetime)).toBe(expected);
});

it.each([
  [59, 2, 28], [60, 2, 29], [61, 3, 1],
])("matches day month and year across Excel's leap bug at serial %s", (serial, month, day) => {
  expect(matchesWorksheetFilterCriterion(value(serial), group({grouping: "day", year: 1900, month, day}), date)).toBe(true);
  expect(matchesWorksheetFilterCriterion(value(serial), group({grouping: "month", year: 1900, month}), date)).toBe(true);
  expect(matchesWorksheetFilterCriterion(value(serial), group({grouping: "year", year: 1900}), date)).toBe(true);
  expect(matchesWorksheetFilterCriterion(value(serial), group({grouping: "day", year: 1900, month, day: day + 1}), date)).toBe(false);
});

it("requires classification even for blanks or exact values and excludes General, time and text from groups", () => {
  const criterion = group({grouping: "day", year: 2024, month: 3, day: 15});
  expect(() => matchesWorksheetFilterCriterion(value(45366), criterion)).toThrow("Date group criteria require resolved temporal classification.");
  expect(() => matchesWorksheetFilterCriterion(undefined, {...criterion, includeBlank: true} as WorksheetFilterCriterion)).toThrow(TypeError);
  expect(() => matchesWorksheetFilterCriterion(value(45366), {...criterion, values: [45366]} as WorksheetFilterCriterion)).toThrow(TypeError);
  expect(matchesWorksheetFilterCriterion(value(45366), criterion, {temporalKind: undefined})).toBe(false);
  expect(matchesWorksheetFilterCriterion({...value(45366), format: {displayFormat: "[h]:mm"}}, criterion, {temporalKind: "time"})).toBe(false);
  expect(matchesWorksheetFilterCriterion({input: "3/15/2024", value: "3/15/2024"}, criterion, date)).toBe(false);
  expect(matchesWorksheetFilterCriterion(undefined, criterion, date)).toBe(false);
  const mixed = {type: "oneOf" as const, values: ["3/15/2024", false, 42], includeBlank: true,
    dateGroups: [{grouping: "year" as const, year: 2024}]};
  for (const scalar of ["3/15/2024", false, numberBackend.fromNumber(42), null] satisfies CellValue[])
    expect(matchesWorksheetFilterCriterion({input: "", value: scalar}, mixed, {temporalKind: undefined})).toBe(true);
  expect(matchesWorksheetFilterCriterion(value(45366), mixed, date)).toBe(true);
});

it("keys include every group field, grouping and stored group order", () => {
  const original: WorksheetFilterDateGroup = {grouping: "second", year: 2024, month: 3, day: 15, hour: 12, minute: 1, second: 2};
  const key = getWorksheetFilterCriterionKey(group(original));
  for (const patch of [{year: 2025}, {month: 4}, {day: 16}, {hour: 13}, {minute: 2}, {second: 3}, {grouping: "minute" as const}])
    expect(getWorksheetFilterCriterionKey(group({...original, ...patch}))).not.toBe(key);
  const first: WorksheetFilterDateGroup = {grouping: "year", year: 2024}, second: WorksheetFilterDateGroup = {grouping: "year", year: 2025};
  expect(getWorksheetFilterCriterionKey({type: "oneOf", values: [], dateGroups: [first, second]}))
    .not.toBe(getWorksheetFilterCriterionKey({type: "oneOf", values: [], dateGroups: [second, first]}));
  expect(getWorksheetFilterCriterionKey({type: "oneOf", values: []})).not.toBe(getWorksheetFilterCriterionKey(group(first)));
});

it("criterion, worksheet and table clones copy every group record", () => {
  const criterion = {type: "oneOf" as const, values: ["text"], dateGroups: [
    {grouping: "month" as const, year: 2024, month: 3}, {grouping: "year" as const, year: 2025},
  ]};
  const range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
  const tables: Record<string, SpreadsheetTable> = {t: {id: "t", sheetId: "sheet-1", name: "T", range, hasHeaders: true,
    columns: [{id: "c", index: 0, name: "C"}], filter: {criteria: {0: criterion}}}};
  const clones = [cloneFilterCriterion(criterion), cloneWorksheetFilter({range, criteria: {0: criterion}})!.criteria[0],
    cloneSpreadsheetTables(tables).t.filter!.criteria[0]];
  criterion.dateGroups[0].month = 4;
  criterion.dateGroups[1].year = 2026;
  criterion.dateGroups.push({grouping: "year", year: 2027});
  expect(clones).toHaveLength(3);
  for (const clone of clones) expect(clone).toEqual({type: "oneOf", values: ["text"], includeBlank: undefined,
    dateGroups: [{grouping: "month", year: 2024, month: 3}, {grouping: "year", year: 2025}]});
});


it("matches the second group and compares ancestors at month day and second depth", () => {
  const months: WorksheetFilterCriterion = {type: "oneOf", values: [], dateGroups: [
    {grouping: "month", year: 2024, month: 2}, {grouping: "month", year: 2024, month: 3},
  ]};
  expect(matchesWorksheetFilterCriterion(value(45366), months, date)).toBe(true);
  expect(matchesWorksheetFilterCriterion(value(45000), months, date)).toBe(false); // March 15, 2023
  expect(matchesWorksheetFilterCriterion(value(45366), group({grouping: "day", year: 2023, month: 3, day: 15}), date)).toBe(false);
  expect(matchesWorksheetFilterCriterion(value(45366), group({grouping: "day", year: 2024, month: 4, day: 15}), date)).toBe(false);
  expect(matchesWorksheetFilterCriterion(value(45366.5), group({grouping: "second", year: 2023, month: 3, day: 15, hour: 12, minute: 0, second: 0}), datetime)).toBe(false);
  expect(matchesWorksheetFilterCriterion(value(45366.5), group({grouping: "second", year: 2024, month: 4, day: 15, hour: 12, minute: 0, second: 0}), datetime)).toBe(false);
});

it("worksheet and region evaluators accept caller-resolved date classification", () => {
  const sheet: Worksheet = {id: "sheet-1", name: "Sheet1", cells: {
    [cellKey(1, 0)]: value(45366), [cellKey(2, 0)]: value(45366), [cellKey(3, 0)]: value(45397),
  }, borderEdges: {}, merges: {}, columnWidths: {}, rowHeights: {}};
  const filter = {range: {start: {row: 0, col: 0}, end: {row: 3, col: 0}},
    criteria: {0: group({grouping: "month", year: 2024, month: 3})}};
  const classification = (row: number, col: number) => ({temporalKind: row === 1 && col === 0 ? "date" as const : undefined});
  expect(evaluateWorksheetFilter(sheet, filter, classification)).toEqual({2: true, 3: true});
  expect(evaluateWorksheetFilterRegions(sheet, [createWorksheetRangeFilterRegion(sheet.id, filter)!], classification)).toEqual({2: true, 3: true});
});

it("rejects negative serials that round to Excel day zero", () => {
  expect(getSerialDateParts(-0.000001)).toEqual({year: 1900, month: 1, day: 0, hours24: 0, minutes: 0, seconds: 0});
  expect(matchesWorksheetFilterCriterion(value(-0.000001), group({grouping: "year", year: 1900}), date)).toBe(false);
  expect(matchesWorksheetFilterCriterion(value(-0.000001), group({grouping: "month", year: 1900, month: 1}), date)).toBe(false);
});


it.each([
  {kind: "date" as const, serial: 45366, expected: false},
  {kind: "date-time" as const, serial: 45366.5, expected: false},
  {kind: undefined, serial: 45366, expected: true},
  {kind: "time" as const, serial: 45366, expected: true},
  {kind: "date" as const, serial: 45658, expected: true},
])("probe 3 values never select a date outside groups: $kind $serial", ({kind, serial, expected}) => {
  const criterion: WorksheetFilterCriterion = {type: "oneOf", values: [45366, 45366.5],
    dateGroups: [{grouping: "year", year: 2025}]};
  expect(matchesWorksheetFilterCriterion(value(serial), criterion, {temporalKind: kind})).toBe(expected);
});

it("probe 3 preserves blank inclusion and plain values without groups", () => {
  expect(matchesWorksheetFilterCriterion(undefined, {type: "oneOf", values: [45366], includeBlank: true,
    dateGroups: [{grouping: "year", year: 2025}]}, date)).toBe(true);
  expect(matchesWorksheetFilterCriterion(value(45366), {type: "oneOf", values: [45366]}, date)).toBe(true);
});
