import {buildDateSerial} from "@msheet/core/temporal";
import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
const sheetId = "sheet-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {formulaFunctionPacks: [aggregates]}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
}
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const create = () => createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: [aggregates]}, () => {});
async function edit(runtime: WorkbookRuntime, row: number, col: number, input: string) {
  await commit(runtime, {kind: "cells.edit", sheetId, row, col, input});
}
const number = (value: number) => ({kind: "number", value});
const value = (runtime: WorkbookRuntime, row: number, col: number) => runtime.snapshot().cell(sheetId, {row, col})?.value ?? null;
it("fills numbers, dates, weekdays, months, and text-number patterns", async () => {
  const runtime = create();
  try {
    await edit(runtime, 0, 0, "10");
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0)],
      condition: {kind: "list", source: {kind: "literal", values: ["10", "12", "14"]}}, invalidBehavior: "reject", allowBlank: false}});
    await commit(runtime, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(3, 0, 4, 0)],
      condition: {kind: "list", source: {kind: "literal", values: ["Untouched"]}}, invalidBehavior: "reject", allowBlank: true}});
    await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 0, 4, 0),
      options: {kind: "series", direction: "down", seriesType: "number", step: 2, stopValue: 15}});
    expect([0, 1, 2, 3, 4].map(row => value(runtime, row, 0))).toEqual([number(10), number(12), number(14), null, null]);
    expect(runtime.snapshot().dataValidation(sheetId, {row: 2, col: 0})?.rule.condition)
      .toMatchObject({kind: "list", source: {kind: "literal", values: ["10", "12", "14"]}});
    expect(runtime.snapshot().dataValidation(sheetId, {row: 3, col: 0})?.rule.condition)
      .toMatchObject({kind: "list", source: {kind: "literal", values: ["Untouched"]}});
    await edit(runtime, 0, 2, "2026-08-14");
    await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 2, 2, 2),
      options: {kind: "series", direction: "down", seriesType: "weekday", step: 1}});
    expect([0, 1, 2].map(row => value(runtime, row, 2)))
      .toEqual([14, 17, 18].map(day => number(buildDateSerial(2026, 8, day))));
    await edit(runtime, 0, 3, "2026-01-31");
    await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 3, 2, 3),
      options: {kind: "series", direction: "down", seriesType: "month", step: 1}});
    expect([0, 1, 2].map(row => value(runtime, row, 3)))
      .toEqual([buildDateSerial(2026, 1, 31), buildDateSerial(2026, 2, 28), buildDateSerial(2026, 3, 31)].map(number));
    await edit(runtime, 0, 4, "Item 007A");
    await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 4, 2, 4),
      options: {kind: "series", direction: "down", seriesType: "text-number", step: 2}});
    expect([0, 1, 2].map(row => value(runtime, row, 4))).toEqual(["Item 007A", "Item 009A", "Item 011A"]);
  } finally {runtime.dispose();}
});
it("uses bounded weekday arithmetic and rejects unsafe or out-of-range results", async () => {
  const runtime = create();
  async function unchanged(step: number) {
    const before = runtime.snapshot(), notify = vi.fn(), unsubscribe = runtime.subscribe(notify);
    try {
      expect(await runtime.execute({kind: "range.fill", sheetId, range: range(0, 1, 1, 1),
        options: {kind: "series", direction: "down", seriesType: "weekday", step}})).toMatchObject({status: "unchanged"});
      expect(runtime.snapshot()).toBe(before);
      expect(notify).not.toHaveBeenCalled();
      expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})).toBeUndefined();
    } finally {unsubscribe();}
  }
  try {
    await edit(runtime, 0, 0, "2026-08-14");
    await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 0, 1, 0),
      options: {kind: "series", direction: "down", seriesType: "weekday", step: 6}});
    expect(value(runtime, 1, 0)).toEqual(number(buildDateSerial(2026, 8, 24)));
    await edit(runtime, 0, 1, "2026-08-14");
    await unchanged(Number.MAX_SAFE_INTEGER);
    await edit(runtime, 0, 2, "2026-08-14");
    await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 2, 1, 2),
      options: {kind: "series", direction: "down", seriesType: "weekday", step: 1_000_000}});
    expect(value(runtime, 1, 2)).toEqual(number(buildDateSerial(2026, 8, 14) + 1_400_000));
    await unchanged(1e16);
  } finally {runtime.dispose();}
});
