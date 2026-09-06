import { expect, it, vi } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareRangeFormatting } from "../features/range-formatting";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const range = (start: number, end: number) => ({start: {row: start, col: 0}, end: {row: end, col: 0}});

it("formats the exact union of reversed and overlapping ranges in one reversible commit", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  const before = runtime.read().state, listener = vi.fn(), stop = runtime.subscribe(listener);
  const result = await runtime.execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [range(2, 0), range(2, 3), range(7, 7)], format: {bold: true}});
  expect(result.status).toBe("committed");
  expect(listener).toHaveBeenCalledTimes(1);
  stop();
  expect(runtime.snapshot().cells("sheet-1", {start: {row: 0, col: 0}, end: {row: 9, col: 0}}).map(entry => entry.row)).toEqual([0, 1, 2, 3, 7]);
  expect(runtime.snapshot().cell("sheet-1", {row: 2, col: 0})?.format?.bold).toBe(true);
  if (result.status !== "committed") throw new Error("Expected format commit");
  const after = runtime.read().state;
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect((await runtime.execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [range(0, 3)], format: {bold: null}})).status).toBe("committed");
  expect(runtime.snapshot().cell("sheet-1", {row: 2, col: 0})).toBeUndefined();
  expect(runtime.snapshot().cell("sheet-1", {row: 7, col: 0})?.format?.bold).toBe(true);
});

it("rejects invalid ranges, exhausted allocation and protected formatting without partial writes", async () => {
  const grid = {rows: 10, cols: 10};
  expect(prepareRangeFormatting([range(0, 1), range(1, 2)], {italic: true}, grid, budget()).map(write => write.row)).toEqual([0, 1, 2]);
  expect(() => prepareRangeFormatting([range(0, 10)], {}, grid, budget())).toThrow("inside");
  expect(() => prepareRangeFormatting([range(0, 2)], {bold: true}, grid,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 3})))).toThrow("maxMaterializedCells");
  const runtime = new WorkbookRuntime(grid, () => {});
  const before = runtime.read().state;
  expect((await runtime.execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [range(0, 1), range(10, 10)], format: {bold: true}})).status).toBe("rejected");
  expect(runtime.read().state).toBe(before);
  await runtime.execute({kind: "sheet.protect", sheetId: "sheet-1", definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}});
  const protectedState = runtime.read().state;
  expect(await runtime.execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [range(0, 2)], format: {bold: true}})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.read().state).toBe(protectedState);
});

it("formats merged anchors once without creating formatting under covered cells", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  const merged = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
  expect((await runtime.execute({kind: "cells.merge", sheetId: "sheet-1", range: merged, mode: "all", coveredContent: "reject"})).status).toBe("committed");
  const before = runtime.read().state;
  const result = await runtime.execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [
    {start: {row: 1, col: 1}, end: {row: 1, col: 1}}, merged,
  ], format: {bold: true}});
  expect(result.status).toBe("committed");
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.format?.bold).toBe(true);
  for (const point of [{row: 0, col: 1}, {row: 1, col: 0}, {row: 1, col: 1}]) expect(runtime.snapshot().cell("sheet-1", point)).toBeUndefined();
  if (result.status !== "committed") throw new Error("Expected formatting");
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.read().state).toBe(before);
});

it("rejects a mixed ordinary/Pivot result selection atomically", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "5"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Summary", sheetId: "sheet-1", anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  const before = runtime.read().state;
  expect(await runtime.execute({kind: "cells.formatRanges", sheetId: "sheet-1", ranges: [range(10, 10),
    {start: {row: 0, col: 4}, end: {row: 0, col: 4}},
  ], format: {bold: true}})).toMatchObject({status: "rejected", code: "pivotResultCell"});
  expect(runtime.read().state).toBe(before);
});
