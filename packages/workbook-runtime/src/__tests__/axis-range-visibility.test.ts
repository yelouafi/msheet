import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookRuntime} from "../index";
const id = "sheet-1";
const hide = {kind: "sheet.setAxisRangeVisibility" as const, sheetId: id, axis: "row" as const, ranges: [{start: 1, end: 2}], hidden: true};
it("owns overlapping range requests and publishes recalculated results with exact restoration", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 6, formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 1, col: 0, input: "5"}, {row: 2, col: 0, input: "9"},
    {row: 0, col: 3, input: "=SUBTOTAL(109,A2:A3)"}]});
  const before = runtime.snapshot(), observed: unknown[] = [];
  const stop = runtime.subscribe(commit => observed.push(commit.after.cell(id, {row: 0, col: 3})?.value));
  const command = {...hide, ranges: [{start: 2, end: 2}, {start: 1, end: 2}]}, pending = runtime.execute(command);
  command.ranges[0].start = 7;
  const result = await pending; expect(result.status).toBe("committed"); if (result.status !== "committed") throw new Error("Missing commit");
  const after = runtime.snapshot(); expect(after.sheet(id).hiddenRows).toEqual({1: true, 2: true});
  expect(observed).toEqual([{kind: "number", value: 0}]); stop();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
  expect((await runtime.execute(hide)).status).toBe("unchanged");
});
it("clears sparse overrides across a billion rows without enumerating the grid", async () => {
  const runtime = createWorkbookRuntime({rows: 1_000_000_000, cols: 3}, () => {});
  await runtime.execute({...hide, ranges: [{start: 7, end: 7}, {start: 900_000_000, end: 900_000_000}]});
  expect((await runtime.execute({...hide, ranges: [{start: 0, end: 999_999_999}], hidden: false})).status).toBe("committed");
  expect(runtime.snapshot().sheet(id).hiddenRows).toEqual({});
});
it("rejects invalid and over-budget ranges without partial publication", async () => {
  const runtime = createWorkbookRuntime({rows: 1000, cols: 3, calculationLimits: {maxMaterializedCells: 20}}, () => {});
  const before = runtime.snapshot(), observed: unknown[] = []; runtime.subscribe(commit => observed.push(commit));
  for (const ranges of [[{start: -1, end: 1}], [{start: 2, end: 1}], [{start: 0, end: 1000}], [{start: 0.5, end: 2}]]) {
    expect(await runtime.execute({...hide, ranges})).toMatchObject({status: "rejected", code: "invalidAxisVisibility"});
  }
  expect(await runtime.execute({...hide, ranges: [{start: 0, end: 999}]})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.snapshot()).toBe(before); expect(observed).toEqual([]);
});
it("keeps column visibility separate and checks axis protection", async () => {
  const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  await runtime.execute({...hide, axis: "column"}); expect(runtime.snapshot().sheet(id).hiddenColumns).toEqual({1: true, 2: true});
  expect(runtime.snapshot().sheet(id).hiddenRows).toEqual({});
  await runtime.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  const before = runtime.snapshot();
  expect(await runtime.execute({...hide, axis: "column", hidden: false})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(before);
});
