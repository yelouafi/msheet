import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookToolbarMergeReadModel} from "../workbook-toolbar-merges";

const sheetId = "sheet-1";
const area = (r1: number, c1: number, r2: number, c2: number) => ({start: {row: r1, col: c1}, end: {row: r2, col: c2}});
function select(session: ReturnType<typeof createWorkbookSession>, ...ranges: ReturnType<typeof area>[]) {
  session.select(sheetId, {activeCell: ranges[0].start, ranges});
}

it("describes an empty multi-cell selection: nothing to discard and exact merge commands", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  select(session, area(0, 0, 1, 1));
  const model = getWorkbookToolbarMergeReadModel(session.snapshot());
  expect(model).toMatchObject({hasSingleSelectionRange: true, hasMerge: false, limitReached: false});
  expect(model.options).toHaveLength(3);
  expect(model.options.map(option => option.mode)).toEqual(["all", "horizontal", "vertical"]);
  expect(model.options.map(option => option.enabled)).toEqual([true, true, true]);
  expect(model.options.map(option => option.requiresDiscard)).toEqual([false, false, false]);
  expect(model.options.map(option => option.discardCommand)).toEqual([null, null, null]);
  expect(model.options[1].command).toEqual({kind: "cells.merge", sheetId, range: area(0, 0, 1, 1), mode: "horizontal", coveredContent: "reject"});
  expect(model.primary).toEqual({active: false, enabled: true, requiresDiscard: false,
    command: {kind: "cells.merge", sheetId, range: area(0, 0, 1, 1), mode: "all", coveredContent: "reject"}, discardCommand: null});
  session.dispose();
});

it("reports a single cell as unmergeable with no discard requirement", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  select(session, area(2, 2, 2, 2));
  const model = getWorkbookToolbarMergeReadModel(session.snapshot());
  expect(model.options.map(option => option.enabled)).toEqual([false, false, false]);
  expect(model.options.map(option => option.requiresDiscard)).toEqual([false, false, false]);
  expect(model.primary).toMatchObject({enabled: false, requiresDiscard: false, discardCommand: null});
  session.dispose();
});

it("exposes the discard confirmation only for the primary merge that would drop content", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "covered"}]});
  select(session, area(0, 0, 1, 1));
  const model = getWorkbookToolbarMergeReadModel(session.snapshot());
  const revision = session.snapshot().workbook.revision;
  expect(model.primary.requiresDiscard).toBe(true);
  expect(model.primary.discardCommand).toEqual({kind: "session.confirmMerge", sheetId, range: area(0, 0, 1, 1), mode: "all", expectedRevision: revision});
  expect(model.options[0].requiresDiscard).toBe(true);
  session.dispose();
});

it("treats a merged selection as unmerge: active, never a discard, and disabled while editing", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  expect(await session.execute({kind: "cells.merge", sheetId, range: area(0, 0, 1, 1), mode: "all", coveredContent: "reject"})).toMatchObject({status: "committed"});
  select(session, area(0, 0, 1, 1));
  const merged = getWorkbookToolbarMergeReadModel(session.snapshot());
  expect(merged.hasMerge).toBe(true);
  expect(merged.primary).toEqual({active: true, enabled: true, requiresDiscard: false,
    command: {kind: "cells.unmerge", sheetId, range: area(0, 0, 1, 1)}, discardCommand: null});
  session.beginEdit("draft");
  const editing = getWorkbookToolbarMergeReadModel(session.snapshot());
  expect(editing.hasMerge).toBe(true);
  expect(editing.primary.active).toBe(true);
  expect(editing.primary.enabled).toBe(false);
  session.dispose();
});

it("disables unmerge on a protected sheet that does not allow formatting cells", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.merge", sheetId, range: area(0, 0, 1, 1), mode: "all", coveredContent: "reject"});
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  select(session, area(0, 0, 1, 1));
  const model = getWorkbookToolbarMergeReadModel(session.snapshot());
  expect(model.hasMerge).toBe(true);
  expect(model.primary.enabled).toBe(false);
  session.dispose();
});

it("ignores merges under a multi-range selection instead of inspecting its first area", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.merge", sheetId, range: area(0, 0, 1, 1), mode: "all", coveredContent: "reject"});
  select(session, area(0, 0, 1, 1), area(5, 5, 6, 6));
  const model = getWorkbookToolbarMergeReadModel(session.snapshot());
  expect(model).toMatchObject({hasSingleSelectionRange: false, hasMerge: false, limitReached: false});
  expect(model.options.map(option => option.enabled)).toEqual([false, false, false]);
  expect(model.options.map(option => option.requiresDiscard)).toEqual([false, false, false]);
  expect(model.primary).toEqual({active: false, enabled: false, requiresDiscard: false, command: null, discardCommand: null});
  session.dispose();
});

it("flags limitReached when scanning existing merges exceeds the calculation budget", async () => {
  const session = createWorkbookSession({rows: 50, cols: 50, calculationLimits: {maxCellReads: 2}}, () => {});
  for (const range of [area(10, 10, 11, 11), area(20, 20, 21, 21), area(30, 30, 31, 31)])
    expect(await session.execute({kind: "cells.merge", sheetId, range, mode: "all", coveredContent: "reject"})).toMatchObject({status: "committed"});
  select(session, area(0, 0, 1, 1));
  const model = getWorkbookToolbarMergeReadModel(session.snapshot());
  expect(model.limitReached).toBe(true);
  expect(model.hasMerge).toBe(false);
  expect(model.options.map(option => option.enabled)).toEqual([false, false, false]);
  expect(model.primary.enabled).toBe(false);
  session.dispose();
});

it("flags limitReached when only some merge modes can be inspected within the budget", async () => {
  const session = createWorkbookSession({rows: 50, cols: 50, calculationLimits: {maxCellReads: 2}}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1"}]});
  select(session, area(0, 0, 9, 9));
  const model = getWorkbookToolbarMergeReadModel(session.snapshot());
  expect(model.limitReached).toBe(true);
  expect(model.options.map(option => option.enabled)).toEqual([true, false, false]);
  session.dispose();
});
