import {resolvedColorHex} from "@msheet/core/colors";
import { expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { WorkbookCommand } from "../commands";

async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected commit");
  return result.commit;
}
const sheetId = "sheet-1", coord = {row: 0, col: 0};

it("composes owned table, authored and conditional styling on a retained version", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await commit(runtime, {kind: "table.create", sheetId, start: coord, end: {row: 2, col: 0}});
  await commit(runtime, {kind: "cells.format", sheetId, writes: [{...coord, format: {bgColor: "#ff0000"}}]});
  const before = runtime.snapshot();
  const edit = await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [{start: coord, end: coord}], condition: {type: "formula", formula: "=1=1"}, format: {bgColor: "#0000ff", bold: false},
  }});
  const after = runtime.snapshot();
  expect(before.format(sheetId, coord)).toMatchObject({format: {bgColor: {hex: "#ff0000"}, bold: true}, hidden: false});
  expect(after.format(sheetId, coord)).toMatchObject({format: {bgColor: {hex: "#0000ff"}, bold: false}, hidden: false});
  expect(after.cell(sheetId, coord)?.format?.bgColor).toBe("#ff0000");
  expect(() => { (after.format(sheetId, coord).format as {bold: boolean}).bold = true; }).toThrow();
  expect((await runtime.restore(edit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().format(sheetId, coord)).toEqual(before.format(sheetId, coord));
  expect(after.format(sheetId, coord).format?.bgColor).toEqual({hex: "#0000ff"});
});

it("replays volatile formatting despite clock changes, read order and history revisions", async () => {
  vi.useFakeTimers();
  const ambient = vi.spyOn(Math, "random").mockReturnValue(0.42);
  try {
    vi.setSystemTime(new Date("2026-01-01T12:00:00Z"));
    const runtime = new WorkbookRuntime({rows: 30, cols: 3, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: coord, end: {row: 19, col: 0}}],
      condition: {type: "formula", formula: "=AND(NOW()<DATE(2030,1,1),RAND()>0.5)"}, format: {bold: true},
    }});
    const before = runtime.snapshot();
    const values = Array.from({length: 20}, (_, row) => before.format(sheetId, {row, col: 0}));
    expect(values.some(value => value.format?.bold)).toBe(true);
    expect(values.some(value => !value.format?.bold)).toBe(true);
    vi.setSystemTime(new Date("2040-01-01T12:00:00Z"));
    ambient.mockImplementation(() => {throw new Error("Read accessed ambient randomness");});
    for (let row = 19; row >= 0; row--) {
      expect(before.format(sheetId, {row, col: 0})).toEqual(values[row]);
      expect(runtime.snapshot().format(sheetId, {row, col: 0})).toEqual(values[row]);
    }
    ambient.mockReturnValue(0.75);
    const edit = await commit(runtime, {kind: "workbook.recalculate", mode: "volatile"});
    expect(Array.from({length: 20}, (_, row) => runtime.snapshot().format(sheetId, {row, col: 0}).format?.bold)).toEqual(Array(20).fill(undefined));
    ambient.mockImplementation(() => {throw new Error("History accessed ambient randomness");});
    expect((await runtime.restore(edit.history, "undo")).status).toBe("committed");
    for (let row = 0; row < 20; row++) expect(runtime.snapshot().format(sheetId, {row, col: 0})).toEqual(values[row]);
    expect((await runtime.restore(edit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().format(sheetId, coord).format?.bold).toBeUndefined();
  } finally {ambient.mockRestore(); vi.useRealTimers();}
});

it("uses the same volatile rule results for committed color filters and snapshot reads", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 3, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [{start: coord, end: {row: 19, col: 0}}], condition: {type: "formula", formula: "=RAND()>0.5"}, format: {bgColor: "#ff0000"},
  }});
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId},
    range: {start: coord, end: {row: 19, col: 0}}, hasHeaders: false,
    criteria: {0: {type: "color", target: "bgColor", color: "#ff0000"}}});
  const snapshot = runtime.snapshot(), hidden = snapshot.sheet(sheetId).filteredRows;
  for (let row = 19; row >= 0; row--) {
    expect(hidden[row] === true).toBe((snapshot.format(sheetId, {row, col: 0}).format?.bgColor ? resolvedColorHex(snapshot.format(sheetId, {row, col: 0}).format!.bgColor!) : undefined) !== "#ff0000");
  }
});

it("isolates invalid and over-budget format reads from subsequent reads and commands", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxArrayCells: 3}}, () => {});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [{start: coord, end: coord}], condition: {type: "formula", formula: "=SUM(SEQUENCE(2,2))>0"}, format: {bold: true},
  }});
  expect(() => runtime.snapshot().format("missing", coord)).toThrow(RangeError);
  expect(() => runtime.snapshot().format(sheetId, {row: -1, col: 0})).toThrow(RangeError);
  expect(() => runtime.snapshot().format(sheetId, coord)).toThrow("maxArrayCells");
  expect(runtime.snapshot().format(sheetId, {row: 1, col: 0}).format).toEqual({textColor: {hex: "#000000"}});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "7"}]});
  expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 7});
});
