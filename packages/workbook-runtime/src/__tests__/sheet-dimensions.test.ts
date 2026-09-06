import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { WorkbookCommand } from "../commands";

it("owns row and column overrides, normalizes minimum sizes and restores exact versions", async () => {
  const runtime = new WorkbookRuntime({rows: 5, cols: 5}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=1+2"}]});
  const before = runtime.read().state;
  const write = {index: 1, size: 41.5};
  let notifications = 0; runtime.subscribe(() => notifications++);
  const pending = runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [write, {index: 2, size: 0}]},
    {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 0, size: 0}, {index: 1, size: 160}]},
  ]});
  write.size = 99;
  const outcome = await pending;
  expect(outcome.status).toBe("committed");
  if (outcome.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.sheets["sheet-1"]).toMatchObject({rowHeights: {1: 41.5, 2: 4}, columnWidths: {0: 30, 1: 160}});
  expect(after.calculation).toBe(before.calculation); expect(notifications).toBe(1);
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 1, size: null}]});
  expect(runtime.read().state.document.sheets["sheet-1"].rowHeights).toEqual({2: 4});
});

it("treats final duplicate writes as authoritative and avoids empty overrides", async () => {
  const runtime = new WorkbookRuntime({}, () => {}), before = runtime.read().state;
  expect(await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 60}, {index: 0, size: null}]}))
    .toMatchObject({status: "unchanged"});
  expect(runtime.read().state).toBe(before);
  await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 0, size: 120}]});
  const after = runtime.read().state;
  expect(await runtime.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 0, size: 80}, {index: 0, size: 120}]}))
    .toMatchObject({status: "unchanged"});
  expect(runtime.read().state).toBe(after);
});

it("rejects malformed dimensions and late resource failures without partial overrides", async () => {
  const runtime = new WorkbookRuntime({rows: 5, cols: 5, calculationLimits: {maxMaterializedCells: 2}}, () => {}), before = runtime.read().state;
  const base = {kind: "sheet.setDimensions" as const, sheetId: "sheet-1", axis: "row" as const};
  for (const write of [{index: -1, size: 20}, {index: 5, size: 20}, {index: 1.5, size: 20}, {index: 1, size: Infinity}, {index: 1, size: "20"}]) {
    expect(await runtime.execute({...base, writes: [{index: 0, size: 40}, write]} as unknown as WorkbookCommand)).toMatchObject({status: "rejected", code: "invalidSheetDimensions"});
    expect(runtime.read().state).toBe(before);
  }
  expect(await runtime.execute({...base, writes: [0, 1, 2].map(index => ({index, size: 40}))})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read().state).toBe(before);
});
