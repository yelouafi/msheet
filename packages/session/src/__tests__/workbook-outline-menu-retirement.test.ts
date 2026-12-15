import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Must use the current session");});
import {createWorkbookSession, getWorkbookOutlineReadModel} from "../runtime";
const id = "sheet-1";
const create = () => createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
type Session = ReturnType<typeof create>;
type Axis = "row" | "column";
async function selectBand(session: Session, axis: Axis, start: number, end = start) {
  await session.selectHeader(id, {kind: axis, index: start});
  if (end !== start) await session.selectHeader(id, {kind: axis, index: end}, true);
}
async function items(session: Session) {
  const menu = await session.prepareContextMenu(id, {kind: "selection"});
  if (menu.status !== "ready") throw Error("Expected context menu");
  return menu.readModel.sections.flatMap(section => section.items);
}
it.each(["row", "column"] as const)("groups and ungroups %s bands through menu descriptors with exact history", async axis => {
  const session = create(), field = axis === "row" ? "rowGroups" : "columnGroups";
  try {
    await selectBand(session, axis, 2, 4);
    const menu = await items(session), group = menu.find(item => item.id === `${axis}.group`)!;
    expect(group.enabled).toBe(true);
    expect(menu.find(item => item.id === `${axis}.ungroup`)?.enabled).toBe(false);
    const before = session.snapshot();
    expect((await session.execute(group.command!)).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.sheet(id)[field]).toMatchObject([{start: 2, end: 4, collapsed: false}]);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    const ungroup = (await items(session)).find(item => item.id === `${axis}.ungroup`)!;
    expect(ungroup.enabled).toBe(true);
    expect((await session.execute(ungroup.command!)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(id)[field]).toEqual([]);
  } finally {session.dispose();}
});
it.each(["row", "column"] as const)("collapses a whole %s band in one entry and skips hidden cells", async axis => {
  const session = create(), index = axis === "row" ? 0 : 1;
  try {
    await selectBand(session, axis, 1, 3);
    await session.execute({kind: "session.groupSelection", axis, operation: "group"});
    session.clearHistory(); const before = session.snapshot();
    expect((await session.execute(getWorkbookOutlineReadModel(before).axes[index].groups[0].command)).status).toBe("committed");
    const after = session.snapshot(), cell = axis === "row" ? {row: 4, col: 0} : {row: 0, col: 4};
    expect(after.history.undoDepth).toBe(1);
    expect(after.selection).toEqual({activeCell: cell, ranges: [{whole: axis === "row" ? "rows" : "columns", start: cell, end: axis === "row" ? {row: 4, col: 7} : {row: 11, col: 4}}]});
    // Direct address selection can include hidden cells; directional navigation skips them.
    session.goTo("A1"); session.navigate(axis === "row" ? "down" : "right");
    expect(session.snapshot().selection.activeCell).toEqual(cell);
    session.navigate(axis === "row" ? "up" : "left");
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().selection).toEqual(after.selection);
  } finally {session.dispose();}
});
it("enables Show hidden for manual and filter overrides while preserving outlines", async () => {
  const session = create();
  try {
    await session.pasteText("Label\nkeep\nhide");
    await session.execute({kind: "outline.create", sheetId: id, axis: "row", start: 1, end: 2, collapsed: true});
    await selectBand(session, "row", 3);
    expect((await items(session)).find(item => item.id === "row.show")?.enabled).toBe(false);
    await session.execute(getWorkbookOutlineReadModel(session.snapshot()).axes[0].groups[0].command);
    await session.execute({kind: "filter.set", target: {kind: "range", sheetId: id}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, criteria: {0: {type: "oneOf", values: ["keep"]}}});
    expect(session.snapshot().workbook.sheet(id).filteredRows).toEqual({2: true});
    const rowShows = (await items(session)).filter(item => item.id === "row.show");
    expect(rowShows).toHaveLength(1); expect(rowShows[0].enabled).toBe(true);
    const filtered = session.snapshot().workbook;
    expect((await session.execute(rowShows[0].command!)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(id).filteredRows).toEqual({});
    expect(session.snapshot().workbook.sheet(id).rowGroups).toEqual(filtered.sheet(id).rowGroups);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(filtered.document());
    await session.execute({kind: "outline.create", sheetId: id, axis: "column", start: 1, end: 2, collapsed: true});
    await selectBand(session, "column", 3);
    expect((await items(session)).find(item => item.id === "column.show")?.enabled).toBe(false);
    await session.execute({kind: "sheet.setAxisVisibility", sheetId: id, axis: "column", writes: [{index: 4, hidden: true}]});
    const before = session.snapshot().workbook.sheet(id);
    const show = (await items(session)).find(item => item.id === "column.show")!;
    expect(show.enabled).toBe(true); expect((await session.execute(show.command!)).status).toBe("committed");
    const after = session.snapshot().workbook.sheet(id);
    expect(after.hiddenColumns).toEqual({}); expect(after.columnGroups).toEqual(before.columnGroups);
    expect(after.rowGroups).toEqual(before.rowGroups); expect(after.filteredRows).toEqual(before.filteredRows);
  } finally {session.dispose();}
});
it("sets nested outline depth in one entry and restores document and selection", async () => {
  const session = create();
  try {
    for (const [start, end] of [[1, 6], [2, 3]]) await session.execute({kind: "outline.create", sheetId: id, axis: "row", start, end, collapsed: false});
    await selectBand(session, "row", 2, 3); session.clearHistory(); const before = session.snapshot();
    expect((await session.execute(getWorkbookOutlineReadModel(before).axes[0].levels[1].command)).status).toBe("committed");
    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(1);
    expect(after.workbook.sheet(id).rowGroups).toMatchObject([{start: 1, end: 6, collapsed: false}, {start: 2, end: 3, collapsed: true}]);
    expect(after.selection.ranges).toEqual([{whole: "rows", start: {row: 4, col: 0}, end: {row: 4, col: 7}}]);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(session.snapshot().selection).toEqual(after.selection);
  } finally {session.dispose();}
});
