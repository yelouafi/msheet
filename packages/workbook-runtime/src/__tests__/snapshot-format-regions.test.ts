import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { WorkbookCommand } from "../commands";

const sheetId = "sheet-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed");
}

it("returns dense immutable row-major formatting including blank cells and volatile rules", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const range = {start: {row: 2, col: 2}, end: {row: 0, col: 0}};
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [range], condition: {type: "formula", formula: "=RAND()>0.5"}, format: {bold: true},
  }});
  const snapshot = runtime.snapshot(), entries = snapshot.formats(sheetId, range);
  expect(entries.map(({row, col}) => [row, col])).toEqual([[0, 0], [0, 1], [0, 2], [1, 0], [1, 1], [1, 2], [2, 0], [2, 1], [2, 2]]);
  expect(snapshot.cells(sheetId, range)).toEqual([]);
  for (const {row, col, ...format} of entries) expect(format).toEqual(snapshot.format(sheetId, {row, col}));
  expect(Object.isFrozen(entries)).toBe(true);
  expect(Object.isFrozen(entries[0])).toBe(true);
  await commit(runtime, {kind: "conditionalFormat.remove", sheetId, ruleIds: ["rule-1"]});
  expect(snapshot.formats(sheetId, range)).toEqual(entries);
  expect(runtime.snapshot().formats(sheetId, range)).toHaveLength(9);
  expect(runtime.snapshot().formats(sheetId, range).map(entry => entry.format)).toEqual(Array(9).fill({textColor: {hex: "#000000"}}));
});

it("shares statistical evaluation within a region under a budget that excludes per-cell rescans", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 3, calculationLimits: {maxCellReads: 80}}, () => {});
  const range = {start: {row: 0, col: 0}, end: {row: 19, col: 0}};
  await commit(runtime, {kind: "cells.write", sheetId, writes: Array.from({length: 20}, (_, row) => ({row, col: 0, input: String(row % 5)}))});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [range], condition: {type: "duplicateValues", operator: "duplicate"}, format: {bold: true},
  }});
  const snapshot = runtime.snapshot();
  for (let attempt = 0; attempt < 3; attempt++) {
    const entries = snapshot.formats(sheetId, range);
    expect(entries).toHaveLength(20);
    expect(entries.every(entry => entry.format?.bold === true)).toBe(true);
  }
});

it("discards partial region output on a later evaluation failure without poisoning other reads", async () => {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: FORMULA_FUNCTION_PACKS, calculationLimits: {maxArrayCells: 3}}, () => {});
  await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {bold: true}}]});
  await commit(runtime, {kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
    condition: {type: "formula", formula: "=SUM(SEQUENCE(2,2))>0"}, format: {bold: true},
  }});
  const snapshot = runtime.snapshot();
  expect(() => snapshot.formats(sheetId, {start: {row: 0, col: 0}, end: {row: 1, col: 0}})).toThrow("maxArrayCells");
  expect(snapshot.formats(sheetId, {start: {row: 0, col: 0}, end: {row: 0, col: 0}})).toEqual([{row: 0, col: 0, textColorSource: "default", textColorAutomatic: true, format: {bold: true, textColor: {hex: "#000000"}}, hidden: false}]);
  await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "7"}]});
  expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.value).toEqual({kind: "number", value: 7});
});

it("validates local bounds and reserves the complete requested area before format evaluation", () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxArrayCells: 3}}, () => {});
  const snapshot = runtime.snapshot(), range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
  expect(() => snapshot.formats(sheetId, range)).toThrow("maxArrayCells");
  expect(() => snapshot.formats("missing", range)).toThrow(RangeError);
  expect(() => snapshot.formats(sheetId, {...range, sheet: "Sheet1"})).toThrow(RangeError);
  expect(() => snapshot.formats(sheetId, {...range, end: {row: 10, col: 0}})).toThrow(RangeError);
  expect(snapshot.formats(sheetId, {start: {row: 0, col: 0}, end: {row: 0, col: 0}})).toEqual([{row: 0, col: 0, textColorSource: "default", textColorAutomatic: true, format: {textColor: {hex: "#000000"}}, hidden: false}]);
});
