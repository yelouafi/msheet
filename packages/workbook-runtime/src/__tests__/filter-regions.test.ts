import {readSheetFilteredRows} from "../read-sheet-filtered-rows";
import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { WorkbookCommand } from "../commands";

const target = (filterId: string) => ({kind: "range" as const, sheetId: "sheet-1", filterId});
const range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};

it("owns independent filter regions, includes headerless first rows and excludes totals", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "2"}, {row: 1, col: 0, input: "8"}, {row: 2, col: 0, input: "0"},
    {row: 4, col: 0, input: "Caption"}, {row: 5, col: 0, input: "3"},
  ]});
  const command = {kind: "filter.set", target: target("first"), range, hasHeaders: false, hasTotals: true,
    criteria: {0: {type: "greaterThan", value: 5}}} satisfies WorkbookCommand;
  const pending = runtime.execute(command); command.criteria[0].value = 99;
  expect(await pending).toMatchObject({status: "committed"});
  expect(readSheetFilteredRows(runtime.read().state.document, "sheet-1")).toEqual({0: true});
  expect(await runtime.execute({kind: "filter.set", target: target("second"),
    range: {start: {row: 4, col: 0}, end: {row: 5, col: 0}}, criteria: {0: {type: "greaterThan", value: 4}}})).toMatchObject({status: "committed"});
  const before = runtime.read().state;
  expect(readSheetFilteredRows(before.document, "sheet-1")).toEqual({0: true, 5: true});
  const removed = await runtime.execute({kind: "filter.remove", target: target("first")});
  expect(removed.status).toBe("committed"); if (removed.status !== "committed") return;
  const after = runtime.read().state;
  expect(Object.keys(after.document.sheets["sheet-1"].filters!)).toEqual(["second"]);
  expect(readSheetFilteredRows(after.document, "sheet-1")).toEqual({5: true});
  await runtime.restore(removed.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(removed.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("rejects malformed geometry and late batch failures without changing any filter", async () => {
  const runtime = new WorkbookRuntime({}, () => {}), before = runtime.read().state;
  const valid = {kind: "filter.set", target: target("__proto__"), range, criteria: {0: {type: "nonBlank"}}} satisfies WorkbookCommand;
  for (const invalid of [
    {...valid, target: target("")}, {...valid, target: {...valid.target, filterId: null}},
    {...valid, hasHeaders: null}, {...valid, hasTotals: "yes"},
    {...valid, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, hasHeaders: true, hasTotals: true},
  ]) {
    expect(await runtime.execute(invalid as unknown as WorkbookCommand)).toMatchObject({status: "rejected"});
    expect(runtime.read().state).toBe(before);
  }
  expect(await runtime.execute({kind: "workbook.batch", commands: [valid, {kind: "sheet.delete", sheetId: "sheet-1"}]})).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(before);
  expect(await runtime.execute(valid)).toMatchObject({status: "committed"});
  expect(Object.keys(runtime.read().state.document.sheets["sheet-1"].filters!)).toEqual(["__proto__"]);
});

it("updates sort metadata only for filters with the exact sorted body", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "9"}, {row: 1, col: 0, input: "2"}]});
  await runtime.execute({kind: "filter.set", target: target("withTotals"), range, hasHeaders: false, hasTotals: true, criteria: {}});
  await runtime.execute({kind: "filter.set", target: target("different"), range, hasHeaders: false, criteria: {}});
  const keys = [{kind: "value" as const, col: 0, order: "asc" as const}];
  expect(await runtime.execute({kind: "range.sort", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, hasHeaders: false, keys})).toMatchObject({status: "committed"});
  const filters = runtime.read().state.document.sheets["sheet-1"].filters!;
  expect(filters.withTotals.sort).toEqual(keys[0]);
  expect(filters.different.sort).toBeUndefined();
});

it("budgets even empty filter regions and discards the whole batch on exhaustion", async () => {
  const runtime = new WorkbookRuntime({calculationLimits: {maxDependencyEdges: 2}}, () => {});
  const before = runtime.read().state;
  let publications = 0; runtime.subscribe(() => publications++);
  const result = await runtime.execute({kind: "workbook.batch", commands: ["a", "b", "c"].map(filterId => ({
    kind: "filter.set", target: target(filterId), range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}},
    hasHeaders: true, criteria: {},
  }))});
  expect(result).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(publications).toBe(0); expect(runtime.read().state).toBe(before);
});
