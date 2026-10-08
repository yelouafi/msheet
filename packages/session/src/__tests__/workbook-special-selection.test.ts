import { expect, it, vi } from "vitest";
vi.mock("@msheet/workbook", () => { throw Error("Special selection must not load the legacy workbook engine"); });
vi.mock("../SpreadsheetSession", () => { throw Error("Special selection must use the current session"); });
import { createWorkbookSession } from "../workbook-session";
const sheetId = "sheet-1";
it("selects matching values within exact disjoint areas and cancels editing once", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "1"}, {row: 1, col: 1, input: "2"}, {row: 2, col: 2, input: "3"}, {row: 3, col: 3, input: "4"},
  ]});
  const ranges = [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}, {start: {row: 3, col: 3}, end: {row: 4, col: 4}}];
  session.select(sheetId, {activeCell: ranges[0].start, ranges}); session.beginEdit("draft");
  const before = session.snapshot(), listener = vi.fn(); session.subscribe(listener);
  expect(session.selectCellsByKind("constants", {valueTypes: ["numbers"]})).toEqual({ok: true});
  expect(session.snapshot().selection.ranges).toEqual([0, 1, 3].map(index => ({start: {row: index, col: index}, end: {row: index, col: index}})));
  expect(session.snapshot().editing).toBeNull(); expect(listener).toHaveBeenCalledTimes(1);
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  expect(session.snapshot().recentGoToTargets).toBe(before.recentGoToTargets);
  session.dispose(); expect(() => session.selectCellsByKind("blanks")).toThrow("disposed");
});
it("searches the used area from one cell and preserves drafts on missing matches or limits", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 4, input: "42"}]});
  expect(session.selectCellsByKind("constants")).toEqual({ok: true});
  expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 4});
  session.beginEdit("keep"); const before = session.snapshot();
  expect(session.selectCellsByKind("errors")).toEqual({ok: false, code: "noMatchingCells"}); expect(session.snapshot()).toBe(before);
  const limited = createWorkbookSession({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 1}}, () => {});
  limited.beginEdit("keep"); const limitedBefore = limited.snapshot();
  expect(limited.selectCellsByKind("blanks")).toEqual({ok: false, code: "calculationLimit"}); expect(limited.snapshot()).toBe(limitedBefore);
  session.dispose(); limited.dispose();
});

it("selects only the blank cells within the selected rectangle", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.pasteText("10\t=A1+5\t=UNKNOWN()\n\ttext");
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 2}}]});
    const before = session.snapshot();
    expect(session.selectCellsByKind("blanks")).toEqual({ok: true});
    expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 0}, ranges: [
      {start: {row: 1, col: 0}, end: {row: 1, col: 0}},
      {start: {row: 1, col: 2}, end: {row: 1, col: 2}},
    ]});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toBe(before.history);
    expect(session.snapshot().recentGoToTargets).toBe(before.recentGoToTargets);
  } finally { session.dispose(); }
});
it("finds formulas across the used area from a distant single-cell selection", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "10"}, {row: 0, col: 1, input: "=A1+5"},
      {row: 4, col: 4, input: "Local"}, {row: 4, col: 5, input: "Region"},
    ]});
    session.goTo("E5"); const before = session.snapshot();
    expect(session.selectCellsByKind("formulas")).toEqual({ok: true});
    expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 1}, ranges: [
      {start: {row: 0, col: 1}, end: {row: 0, col: 1}},
    ]});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().history).toBe(before.history);
    expect(session.snapshot().recentGoToTargets).toBe(before.recentGoToTargets);
  } finally { session.dispose(); }
});
it("filters constant text and formula errors by value subtype", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.pasteText("10\ttext\t=A1+5\t=UNKNOWN()");
    for (const [kind, valueType, col] of [["constants", "text", 1], ["formulas", "errors", 3]] as const) {
      session.goTo("A1:D1"); const before = session.snapshot();
      expect(session.selectCellsByKind(kind, {valueTypes: [valueType]})).toEqual({ok: true});
      expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col}, ranges: [
        {start: {row: 0, col}, end: {row: 0, col}},
      ]});
      expect(session.snapshot().workbook).toBe(before.workbook);
      expect(session.snapshot().history).toBe(before.history);
      expect(session.snapshot().recentGoToTargets).toBe(before.recentGoToTargets);
    }
  } finally { session.dispose(); }
});
