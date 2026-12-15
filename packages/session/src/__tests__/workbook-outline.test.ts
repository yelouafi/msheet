import {reconcileWorkbookOutlineSelection} from "../workbook-axis-visibility";
import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookOutlineReadModel, getWorkbookOutlineSelectionOptions} from "../workbook-outline";
const id = "sheet-1";
const create = () => createWorkbookSession({rows: 10, cols: 10}, () => {});
const group = (axis: "row" | "column", operation: "group" | "ungroup" = "group") => ({kind: "session.groupSelection" as const, axis, operation});
it.each(["row", "column"] as const)("groups, collapses and ungroups %s with exact undo/redo selection", async axis => {
  const session = create(), index = axis === "row" ? 0 : 1, field = axis === "row" ? "rowGroups" : "columnGroups";
  await session.selectHeader(id, {kind: axis, index: 1}); await session.selectHeader(id, {kind: axis, index: 3}, true);
  const selection = session.snapshot().selection;
  expect((await session.execute(group(axis))).status).toBe("committed");
  expect(session.snapshot().selection).toEqual(selection);
  expect(session.snapshot().workbook.sheet(id)[field]).toMatchObject([{start: 1, end: 3, collapsed: false}]);
  const before = session.snapshot();
  await session.execute(getWorkbookOutlineReadModel(before).axes[index].groups[0].command);
  const after = session.snapshot();
  expect(after.selection.activeCell).toEqual(axis === "row" ? {row: 4, col: 0} : {row: 0, col: 4});
  await session.undo(); expect(session.snapshot().selection).toEqual(before.selection);
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo(); expect(session.snapshot().selection).toEqual(after.selection);
  expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  await session.execute(getWorkbookOutlineReadModel(session.snapshot()).axes[index].groups[0].command);
  await session.selectHeader(id, {kind: axis, index: 2});
  await session.execute(group(axis, "ungroup"));
  expect(session.snapshot().workbook.sheet(id)[field]).toEqual([]); session.dispose();
});
it("sets nested levels in one undo entry and rejects stale descriptors", async () => {
  const session = create();
  for (const [start, end] of [[1, 7], [2, 4], [5, 6]]) {
    await session.selectHeader(id, {kind: "row", index: start}); await session.selectHeader(id, {kind: "row", index: end}, true);
    await session.execute(group("row"));
  }
  const model = getWorkbookOutlineReadModel(session.snapshot()).axes[0];
  expect(model.groups.map(group => group.level)).toEqual([1, 2, 2]);
  session.clearHistory();
  expect((await session.execute(model.levels[1].command)).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(id).rowGroups.map(group => group.collapsed)).toEqual([false, true, true]);
  expect(session.snapshot().history.undoDepth).toBe(1);
  expect(await session.execute(model.levels[0].command)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.undo(); expect(session.snapshot().workbook.sheet(id).rowGroups.every(group => !group.collapsed)).toBe(true);
  session.dispose();
});
it("rejects duplicate, crossing and whole-axis groups and removes the smallest containing group", async () => {
  const session = create();
  for (const [start, end] of [[1, 7], [2, 4]]) {
    session.goTo(`${start + 1}:${end + 1}`); await session.execute(group("row"));
  }
  expect((await session.execute(group("row"))).status).toBe("rejected");
  session.goTo("4:7"); expect((await session.execute(group("row"))).status).toBe("rejected");
  await session.selectHeader(id, {kind: "all"}); expect(getWorkbookOutlineSelectionOptions(session.snapshot(), "row")[0].enabled).toBe(false);
  expect((await session.execute(group("row"))).status).toBe("rejected");
  session.goTo("A4"); await session.execute(group("row", "ungroup"));
  expect(session.snapshot().workbook.sheet(id).rowGroups).toMatchObject([{start: 1, end: 7}]); session.dispose();
});
it("retains newer navigation and owns queued grouping input", async () => {
  const session = create(), input = group("row");
  const pending = session.execute(input); Object.assign(input, {axis: "column"}); session.goTo("F6"); await pending;
  expect(session.snapshot().workbook.sheet(id).rowGroups).toMatchObject([{start: 0, end: 0}]);
  expect(session.snapshot().selection.activeCell).toEqual({row: 5, col: 5});
  const collapse = session.execute(getWorkbookOutlineReadModel(session.snapshot()).axes[0].groups[0].command);
  session.goTo("G7"); await collapse;
  expect(session.snapshot().selection.activeCell).toEqual({row: 6, col: 6}); session.dispose();
});
it("preserves sparse manual overrides and rejects collapsing the last visible interval", async () => {
  const session = createWorkbookSession({rows: 1_000_000, cols: 3}, () => {});
  await session.execute({kind: "outline.create", sheetId: id, axis: "row", start: 0, end: 999_998, collapsed: false});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 999_999, hidden: true}]});
  const before = session.snapshot();
  expect(getWorkbookOutlineReadModel(before).axes[0].groups[0].enabled).toBe(false);
  expect((await session.execute(getWorkbookOutlineReadModel(before).axes[0].groups[0].command)).status).toBe("rejected");
  expect(session.snapshot()).toBe(before);
  await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "row", writes: [{index: 999_999, hidden: false}, {index: 3, hidden: true}]});
  await session.execute(getWorkbookOutlineReadModel(session.snapshot()).axes[0].groups[0].command);
  expect(session.snapshot().selection.activeCell.row).toBe(999_999);
  await session.execute(getWorkbookOutlineReadModel(session.snapshot()).axes[0].groups[0].command);
  expect(session.snapshot().workbook.sheet(id).hiddenRows).toEqual({3: true}); session.dispose();
});
it("rejects outline changes while editing or protected without changing history", async () => {
  const session = create(); session.beginEdit(); const editing = session.snapshot();
  expect((await session.execute(group("row"))).status).toBe("rejected"); expect(session.snapshot()).toBe(editing); session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  const before = session.snapshot(); expect((await session.execute(group("row"))).status).toBe("rejected");
  expect(session.snapshot()).toBe(before); session.dispose();
});


it("explicitly retains the whole sheet when outline level one collapses A:B", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    session.goTo("A:B");
    expect((await session.execute(group("column"))).status).toBe("committed");
    await session.selectHeader(id, {kind: "all"});
    const before = session.snapshot().selection;
    const levels = getWorkbookOutlineReadModel(session.snapshot()).axes[1].levels;
    expect(levels).toHaveLength(2);
    expect((await session.execute(levels[0].command)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(id).columnGroups).toMatchObject([{start: 0, end: 1, collapsed: true}]);
    expect(session.snapshot().workbook.sheet(id).columnGroups).toHaveLength(1);
    const expected = {activeCell: {row: 0, col: 2}, ranges: [{start: {row: 0, col: 0}, end: {row: 19, col: 9}, whole: "sheet"}]};
    expect(session.snapshot().selection).toEqual(expected);
    expect(session.snapshot().selectionFocus).toEqual({row: 0, col: 2, axis: "column"});
    expect(reconcileWorkbookOutlineSelection(session.snapshot().workbook, id, before, "column")?.selection).toEqual(expected);
  } finally {session.dispose();}
});
