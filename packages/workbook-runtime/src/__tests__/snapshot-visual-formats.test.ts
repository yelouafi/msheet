import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { WorkbookCommand } from "../commands";

const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected commit");
  return result.commit;
}

it("publishes data-bar geometry with formula results and restores both exactly", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "-10"}, {row: 1, col: 0, input: "0"}, {row: 2, col: 0, input: "=B1"}, {row: 0, col: 1, input: "30"},
  ]});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range], format: {},
    condition: {type: "dataBar", color: "#4285f4", negativeColor: "#ea4335", axisColor: "#666666", showValue: false}}});
  const before = runtime.snapshot(), bars = before.formats(sheetId, range);
  expect(bars[0].format?.dataBar).toEqual({color: "#ea4335", direction: "negative", ratio: 1,
    axisRatio: 0.25, axisColor: "#666666", showValue: false});
  expect(bars[1].format?.dataBar?.ratio).toBe(0);
  expect(bars[2].format?.dataBar).toMatchObject({color: "#4285f4", direction: "positive", ratio: 1, axisRatio: 0.25});
  expect(Object.isFrozen(bars[0].format?.dataBar)).toBe(true);
  const notifications: unknown[] = [];
  runtime.subscribe(() => notifications.push(runtime.snapshot().formats(sheetId, range)));
  const edit = await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "10"}]});
  const after = runtime.snapshot();
  expect(after.cell(sheetId, {row: 2, col: 0})?.value).toEqual({kind: "number", value: 10});
  expect(after.formats(sheetId, range).map(entry => entry.format?.dataBar?.axisRatio)).toEqual([0.5, 0.5, 0.5]);
  expect(notifications).toEqual([after.formats(sheetId, range)]);
  expect(before.formats(sheetId, range)).toEqual(bars);
  expect((await runtime.restore(edit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().formats(sheetId, range)).toEqual(bars);
  expect((await runtime.restore(edit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().formats(sheetId, range)).toEqual(after.formats(sheetId, range));
});

it("resolves icon percentile and cross-sheet formula thresholds against the captured version", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await commit(runtime, {kind: "sheet.create", name: "Thresholds"});
  await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "25"}]});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [10, 20, 30].map((value, row) => ({row, col: 0, input: String(value)}))});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range], format: {}, condition: {
    type: "iconSet", iconSet: "3Arrows", showValue: false,
    thresholds: [{type: "percentile", value: 50}, {type: "formula", value: {kind: "formula", formula: "=Thresholds!A1"}}],
  }}});
  const before = runtime.snapshot(), icons = before.formats(sheetId, range);
  expect(icons.map(entry => entry.format?.iconSet?.iconIndex)).toEqual([0, 1, 2]);
  expect(icons[0].format?.iconSet).toEqual({iconSet: "3Arrows", iconIndex: 0, showValue: false});
  expect(Object.isFrozen(icons[0].format?.iconSet)).toBe(true);
  const edit = await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "35"}]});
  expect(runtime.snapshot().formats(sheetId, range).map(entry => entry.format?.iconSet?.iconIndex)).toEqual([0, 1, 1]);
  expect(before.formats(sheetId, range)).toEqual(icons);
  expect((await runtime.restore(edit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().formats(sheetId, range)).toEqual(icons);
});

it("recomputes color-scale statistics after edits without changing retained scale reads", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [0, 10, 20].map((value, row) => ({row, col: 0, input: String(value)}))});
  await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 1, col: 0, format: {bgColor: "#0000ff", italic: true}}]});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {ranges: [range], format: {},
    condition: {type: "colorScale", minColor: "#ff0000", maxColor: "#00ff00"}}});
  const before = runtime.snapshot(), colors = before.formats(sheetId, range);
  expect(colors[0].format?.bgColor).toEqual({hex: "#ff0000"});
  expect(colors[2].format?.bgColor).toEqual({hex: "#00ff00"});
  expect(colors[1].format?.bgColor).not.toEqual({hex: "#00ff00"});
  expect(colors[1].format?.italic).toBe(true);
  const edit = await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "5"}]});
  expect(runtime.snapshot().format(sheetId, {row: 1, col: 0}).format).toMatchObject({bgColor: {hex: "#00ff00"}, italic: true});
  expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.format?.bgColor).toBe("#0000ff");
  expect(before.formats(sheetId, range)).toEqual(colors);
  expect((await runtime.restore(edit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().formats(sheetId, range)).toEqual(colors);
});
