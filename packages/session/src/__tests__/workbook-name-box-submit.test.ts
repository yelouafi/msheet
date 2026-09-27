import { expect, it, vi } from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Name-box submissions must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Name-box submissions must use the current session");});
import { createSelection } from "@msheet/core/selection";
import { createWorkbookSession } from "../workbook-session";
const sheetId = "sheet-1";

it("navigates existing targets, defines captured ranges and rejects queued name collisions", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  expect(await session.commitNameBoxValue(" ")).toEqual({ok: true, mode: "noop"});
  expect(await session.commitNameBoxValue("A1")).toEqual({ok: true, mode: "noop"});
  const first = session.commitNameBoxValue("Data");
  session.select(sheetId, createSelection({row: 5, col: 5}));
  const second = session.commitNameBoxValue("Data");
  expect(await first).toEqual({ok: true, mode: "defineNamedRange"});
  expect(await second).toEqual({ok: false, code: "nameAlreadyExists"});
  expect(Object.values(session.snapshot().workbook.namedRanges)[0]).toMatchObject({name: "Data", start: {row: 0, col: 0}});
  expect(await session.commitNameBoxValue("data")).toEqual({ok: true, mode: "goTo"});
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  await session.undo(); expect(session.snapshot().workbook.namedRanges).toEqual({});
  await session.redo(); expect(Object.keys(session.snapshot().workbook.namedRanges)).toHaveLength(1);
  const before = session.snapshot();
  expect((await session.commitNameBoxValue("bad name")).ok).toBe(false); expect(session.snapshot()).toBe(before);
  const nameTarget = session.snapshot().selection.activeCell;
  expect(await session.commitNameBoxValue("XFE1")).toEqual({ok: true, mode: "defineNamedRange"});
  session.select(sheetId, createSelection({row: 7, col: 7}));
  expect(await session.commitNameBoxValue("XFE1")).toEqual({ok: true, mode: "goTo"});
  expect(session.snapshot().selection.activeCell).toEqual(nameTarget);
  session.dispose();
});

it("binds names to exact Pivot results so they follow report movement", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "5"}]});
  expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 4},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  await session.execute({kind: "name.setPivotResult", name: "Existing", pivotId: "pivot-1"});
  const original = Object.values(session.snapshot().workbook.namedRanges)[0];
  session.select(sheetId, {activeCell: original.start, ranges: [{start: original.start, end: original.end}]});
  expect(await session.commitNameBoxValue("ReportData")).toEqual({ok: true, mode: "defineNamedRange"});
  const named = () => Object.values(session.snapshot().workbook.namedRanges).find(name => name.name === "ReportData")!;
  expect(named().source).toEqual({kind: "pivotTableResult", pivotTableId: "pivot-1"});
  const beforeMove = session.snapshot().workbook;
  expect(beforeMove.pivotResultForRange(sheetId, {start: original.end, end: original.start})).toEqual({kind: "pivotTableResult", pivotTableId: "pivot-1"});
  await session.execute({kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId, anchor: {row: 8, col: 4}}]});
  expect(named().start).toEqual({row: 8, col: 4});
  expect(session.snapshot().workbook.pivotResultForRange(sheetId, {start: original.start, end: original.end})).toBeNull();
  expect(beforeMove.pivotResultForRange(sheetId, {start: original.start, end: original.end})).not.toBeNull();
  session.dispose();
});

it("dismisses only the submitted copy outline for name creation or navigation, preserving no-ops and newer copies", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    session.goTo("B2:C3"); session.copySelection();
    const clipboard = session.snapshot().clipboard;
    expect(await session.commitNameBoxValue(" Budget ")).toEqual({ok: true, mode: "defineNamedRange"});
    expect(Object.values(session.snapshot().workbook.namedRanges)).toEqual([expect.objectContaining({name: "Budget", sheetId, start: {row: 1, col: 1}, end: {row: 2, col: 2}})]);
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    expect(session.snapshot().clipboard).toBe(clipboard);
    session.copySelection(); const before = session.snapshot();
    expect(await session.commitNameBoxValue("Budget")).toEqual({ok: true, mode: "noop"});
    expect(session.snapshot()).toBe(before);
    expect(await session.commitNameBoxValue("1 invalid")).toEqual({ok: false, code: "unknownName"});
    expect(await session.commitNameBoxValue(123 as unknown as string)).toEqual({ok: false, code: "invalidReference"});
    expect(session.snapshot()).toBe(before);
    expect(await session.commitNameBoxValue("D4")).toEqual({ok: true, mode: "goTo"});
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    session.copySelection();
    const pending = session.commitNameBoxValue("Later");
    session.copySelection(); const newer = session.snapshot().clipboard;
    expect(await pending).toEqual({ok: true, mode: "defineNamedRange"});
    expect(session.snapshot().clipboardOverlayVisible).toBe(true);
    expect(session.snapshot().clipboard).toBe(newer);
  } finally { session.dispose(); }
});
