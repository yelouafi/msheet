import {readSheetFilteredRows} from "../read-sheet-filtered-rows";
import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { ConditionalFormatRule } from "@msheet/core/types";
type ConditionalFormatDefinition = Omit<ConditionalFormatRule, "id" | "priority">;

const definition = (formula = "=A1>5"): ConditionalFormatDefinition => ({
  ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}],
  condition: {type: "formula", formula}, format: {bgColor: "#0000ff"},
});

it("creates and updates conditional rules and filters through one command boundary", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "3"}, {row: 1, col: 0, input: "9"}]});
  await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range: definition().ranges[0], hasHeaders: false,
    criteria: {0: {type: "color", target: "bgColor", color: "#0000ff"}}});
  const before = runtime.read().state, input = definition();
  let publications = 0; runtime.subscribe(() => publications++);
  const pending = runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: input});
  input.format.bgColor = "#ff0000";
  const created = await pending;
  expect(created.status).toBe("committed");
  if (created.status !== "committed") throw new Error("Expected create");
  const state = runtime.read().state;
  expect(state.identities.nextRule).toBe(2);
  expect(state.document.sheets["sheet-1"].conditionalFormats![0]).toMatchObject({id: "rule-1", priority: 0, format: {bgColor: "#0000ff"}});
  expect(readSheetFilteredRows(state.document, "sheet-1")).toEqual({0: true, 1: true});
  expect(publications).toBe(1);
  await runtime.restore(created.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(created.commit.history, "redo"); expect(runtime.read().state).toBe(state);
  expect((await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-1", ruleId: "rule-1", definition: definition("=A1<5")})).status).toBe("committed");
  expect(readSheetFilteredRows(runtime.read().state.document, "sheet-1")).toEqual({0: true, 1: true});
  expect(runtime.read().state.identities.nextRule).toBe(2);
  expect((await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-1", ruleId: "rule-1", definition: definition("=A1<5")})).status).toBe("unchanged");
});

it("rolls back provisional rule identities after validation and late batch failure", async () => {
  const runtime = new WorkbookRuntime({}, () => {}), before = runtime.read().state;
  expect(await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: definition("=1+")})).toMatchObject({status: "rejected"});
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "conditionalFormat.create", sheetId: "sheet-1", definition: definition()},
    {kind: "conditionalFormat.update", sheetId: "sheet-1", ruleId: "missing", definition: definition()},
  ]})).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(before);
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: definition()})).status).toBe("committed");
  expect(runtime.read().state.document.sheets["sheet-1"].conditionalFormats![0].id).toBe("rule-1");
});

it("rejects missing Pivot scope owners without consuming rule identities", async () => {
  const runtime = new WorkbookRuntime({}, () => {}), before = runtime.read().state;
  expect(await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {...definition(), ranges: [],
    scope: {kind: "pivotTableValues", pivotTableId: "missing", measureId: "sum"}}})).toMatchObject({status: "rejected", code: "invalidConditionalFormat"});
  expect(runtime.read().state).toBe(before);
});

it("clears coverage without changing relative formula meaning and restores exact history", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "3"}, {row: 1, col: 0, input: "9"}]});
  await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: definition()});
  await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range: definition().ranges[0], hasHeaders: false,
    criteria: {0: {type: "color", target: "bgColor", color: "#0000ff"}}});
  const before = runtime.read().state;
  let publications = 0; runtime.subscribe(() => publications++);
  const cleared = await runtime.execute({kind: "conditionalFormat.clearRanges", sheetId: "sheet-1", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  expect(cleared.status).toBe("committed");
  if (cleared.status !== "committed") throw new Error("Expected clear");
  const after = runtime.read().state;
  expect(after.document.sheets["sheet-1"].conditionalFormats![0]).toMatchObject({id: "rule-1", formulaAnchor: {row: 0, col: 0},
    ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]});
  expect(readSheetFilteredRows(after.document, "sheet-1")).toEqual({0: true});
  expect(after.identities).toBe(before.identities);
  expect(publications).toBe(1);
  await runtime.restore(cleared.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(cleared.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("retains the independent formula anchor when an update omits it after clearing coverage", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "3"}, {row: 1, col: 0, input: "9"}]});
  await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: definition()});
  await runtime.execute({kind: "conditionalFormat.clearRanges", sheetId: "sheet-1", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  await runtime.execute({kind: "filter.set", target: {kind: "range", sheetId: "sheet-1"}, range: definition().ranges[0], hasHeaders: false,
    criteria: {0: {type: "color", target: "bgColor", color: "#0000ff"}}});
  const update = {...definition(), ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}], format: {bgColor: "#0000ff", bold: true}};
  expect((await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-1", ruleId: "rule-1", definition: update})).status).toBe("committed");
  expect(runtime.read().state.document.sheets["sheet-1"].conditionalFormats![0].formulaAnchor).toEqual({row: 0, col: 0});
  expect(readSheetFilteredRows(runtime.read().state.document, "sheet-1")).toEqual({0: true});
  // Explicit rebasing remains available and deliberately changes the formula's meaning.
  await runtime.execute({kind: "conditionalFormat.update", sheetId: "sheet-1", ruleId: "rule-1", definition: {...update, formulaAnchor: {row: 1, col: 0}}});
  expect(readSheetFilteredRows(runtime.read().state.document, "sheet-1")).toEqual({0: true});
});

it("inserts a highest-priority rule atomically while preserving append defaults and history", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "9"}]});
  await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: definition()});
  const before = runtime.read().state;
  let publications = 0; const unsubscribe = runtime.subscribe(() => publications++);
  const result = await runtime.execute({kind: "conditionalFormat.create", position: "first", sheetId: "sheet-1", definition: {...definition(), format: {bgColor: "#ff0000"}, stopIfTrue: true}});
  expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error("Expected insertion");
  const after = runtime.read().state;
  expect(after.document.sheets["sheet-1"].conditionalFormats!.map(rule => [rule.id, rule.priority])).toEqual([["rule-2", 0], ["rule-1", 1]]);
  expect(publications).toBe(1);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: definition()});
  expect(runtime.read().state.document.sheets["sheet-1"].conditionalFormats!.map(rule => rule.id)).toEqual(["rule-2", "rule-1", "rule-3"]);
  const stable = runtime.read().state;
  expect((await runtime.execute({kind: "conditionalFormat.create", position: "invalid" as "first", sheetId: "sheet-1", definition: definition()})).status).toBe("rejected");
  expect(runtime.read().state).toBe(stable);
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "conditionalFormat.create", position: "first", sheetId: "sheet-1", definition: definition()},
    {kind: "conditionalFormat.update", sheetId: "sheet-1", ruleId: "missing", definition: definition()},
  ]})).status).toBe("rejected");
  expect(runtime.read().state).toBe(stable); unsubscribe(); runtime.dispose();
});
