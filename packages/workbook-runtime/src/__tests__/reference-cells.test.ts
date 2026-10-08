import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "../index";
import { readReferenceCells } from "../read-reference-cells";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const area = (sheetId: string, top: number, bottom: number) => ({sheetId, range: {start: {row: top, col: 0}, end: {row: bottom, col: 0}}});

it("reads exact cross-sheet areas densely, preserving blanks and snapshot ownership", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}, {row: 2, col: 0, input: "=1+2"}, {row: 3, col: 0, input: "999"}]});
  await runtime.execute({kind: "cells.annotate", sheetId: "sheet-2", writes: [{row: 4, col: 0, note: {author: "A", text: "Keep"}}]});
  const before = runtime.snapshot(), input = [area("sheet-1", 2, 0), area("sheet-2", 4, 4)];
  const result = before.referenceCells(input);
  expect(result[0].cells.map(entry => entry.cell?.value ?? null)).toEqual([{kind: "number", value: 1}, null, {kind: "number", value: 3}]);
  expect(result[0].cells.map(({row}) => row)).toEqual([0, 1, 2]);
  expect(result[1].cells[0].cell?.note).toEqual({author: "A", text: "Keep"});
  expect(Object.isFrozen(result[1].cells[0].cell?.note)).toBe(true);
  input[0].range.start.row = 9;
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]});
  expect(before.referenceCells([area("sheet-1", 0, 2), area("sheet-2", 4, 4)])).toEqual(result);
});

it("preflights the whole request before content reads and enforces aggregate limits", () => {
  const readCell = vi.fn(() => undefined), ports = {sheetSize: (id: string) => id === "s" ? {rows: 100, cols: 10} : undefined, readCell};
  const limits = resolveCalculationLimits({maxArrayCells: 5});
  const run = (areas: Parameters<typeof readReferenceCells>[0]) => readReferenceCells(areas, limits, createCalculationBudget(limits), ports);
  expect(() => run([area("s", 0, 2), area("s", 4, 6)])).toThrow("maxArrayCells");
  expect(() => run([area("s", 0, 0), area("missing", 0, 0)])).toThrow("does not exist");
  expect(() => run([area("s", 0, 0), area("s", 99, 100)])).toThrow("outside");
  expect(readCell).not.toHaveBeenCalled();
  expect(run([])).toEqual([]);
  const readLimits = resolveCalculationLimits({maxCellReads: 1});
  expect(() => readReferenceCells([area("s", 0, 1)], readLimits, createCalculationBudget(readLimits), ports)).toThrow("maxCellReads");
});

it("rejects accessor and sparse reference inputs without invoking accessors", () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), getter = vi.fn(() => area("sheet-1", 0, 0));
  const input = [area("sheet-1", 0, 0)]; Object.defineProperty(input, "0", {get: getter});
  expect(() => runtime.snapshot().referenceCells(input)).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => runtime.snapshot().referenceCells(new Array(1))).toThrow(TypeError);
});
