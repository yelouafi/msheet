import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { rebaseWorkbookSelectionMemory } from "../workbook-session-selection";
import { getWorkbookCellShiftReadModel } from "../workbook-cell-shift-selection";
const sheetId = "sheet-1";

it.each(["row", "column"] as const)("shifts selected %s cells while retaining the edited rectangle and exact history", async axis => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  session.goTo("B2"); await session.pasteText("7\t9\n11\t13"); session.goTo("B2:C3"); await session.clearHistory();
  const before = session.snapshot();
  expect((await session.execute({kind: "session.shiftSelectionCells", axis, operation: "insert"})).status).toBe("committed");
  const after = session.snapshot(); expect(after.selection).toEqual(before.selection);
  expect(after.workbook.cell(sheetId, axis === "row" ? {row: 3, col: 1} : {row: 1, col: 3})?.value).toEqual({kind: "number", value: 7});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect((await session.execute({kind: "session.shiftSelectionCells", axis, operation: "delete"})).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 7}); session.dispose();
});

it("captures queued selections, respects later navigation and uses the active cell for disjoint selections", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  session.goTo("B2"); await session.pasteText("7");
  const pending = session.execute({kind: "session.shiftSelectionCells", axis: "row", operation: "insert"}); session.goTo("F6");
  expect((await pending).status).toBe("committed"); expect(session.snapshot().selection.activeCell).toEqual({row: 5, col: 5});
  session.select(sheetId, {activeCell: {row: 2, col: 1}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 2, col: 1}, end: {row: 2, col: 1}}]});
  await session.execute({kind: "session.shiftSelectionCells", axis: "column", operation: "insert"});
  expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 2})?.value).toEqual({kind: "number", value: 7});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 2, col: 1}, end: {row: 2, col: 1}}]); session.dispose();
});

it("rejects stale targets and editing and leaves failed shifts out of history", async () => {
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  session.goTo("B3"); await session.pasteText("keep"); session.goTo("B2"); await session.clearHistory();
  const before = session.snapshot();
  expect((await session.execute({kind: "session.shiftSelectionCells", axis: "row", operation: "insert"})).status).toBe("rejected");
  expect(session.snapshot()).toBe(before);
  expect(getWorkbookCellShiftReadModel(session.snapshot()).options).toHaveLength(4);
  session.beginEdit(); expect(getWorkbookCellShiftReadModel(session.snapshot()).options.every(option => !option.enabled)).toBe(true);
  expect((await session.execute({kind: "session.shiftSelectionCells", axis: "row", operation: "delete"})).status).toBe("rejected");
  session.cancelEdit();
  await session.execute({kind: "sheet.create", name: "Other"});
  session.select(sheetId, {activeCell: {row: 2, col: 1}, ranges: [{start: {row: 2, col: 1}, end: {row: 2, col: 1}}]});
  const removal = session.execute({kind: "sheet.delete", sheetId});
  const stale = session.execute({kind: "session.shiftSelectionCells", axis: "row", operation: "delete"});
  await removal; const after = session.snapshot(); expect((await stale).status).toBe("rejected"); expect(session.snapshot()).toBe(after); session.dispose();
});

it("rebases only cells in the lane and restores session selection with exact history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.goTo("B3"); await session.pasteText("7"); await session.clearHistory();
  const before = session.snapshot();
  expect((await session.execute({kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}})).status).toBe("committed");
  const after = session.snapshot();
  expect(after.selection.activeCell).toEqual({row: 3, col: 1});
  expect(after.workbook.sheet(sheetId).rows).toBe(10);
  await session.undo(); expect(session.snapshot().selection).toEqual(before.selection); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo(); expect(session.snapshot().selection).toEqual(after.selection); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  session.goTo("A3");
  await session.execute({kind: "range.shiftCells", sheetId, axis: "row", operation: "delete", range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}});
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 0}); session.dispose();
});

it("bounds partial selections and composes fixed-grid and whole-axis changes without changing lane dimensions", () => {
  const sheets = [{id: sheetId, rows: 10, columns: 10, visibility: "visible" as const}];
  const memory = {[sheetId]: {activeCell: {row: 8, col: 1}, ranges: [{start: {row: 8, col: 0}, end: {row: 8, col: 2}}]}};
  const result = rebaseWorkbookSelectionMemory(sheets, memory, [
    {sheetId, axis: "row", operation: "insert", index: 2, count: 1, lane: {start: 1, end: 1}},
    {sheetId, axis: "row", operation: "delete", index: 0, count: 1},
  ]);
  expect(result[sheetId]).toEqual({activeCell: {row: 8, col: 1}, ranges: [{start: {row: 7, col: 0}, end: {row: 8, col: 2}}]});
  expect(memory[sheetId].activeCell).toEqual({row: 8, col: 1});
});

it.each(["row", "column"] as const)("hides the copied outline only after a successful %s shift, retaining data through history", async axis => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  try {
    await session.pasteText("sentinel");
    expect(session.copySelection().status).toBe("copied");
    const clipboard = session.exportClipboardDocuments();
    session.goTo("C3"); await session.pasteText("deleted");
    // Copy again because paste may consume or replace the visible clipboard state.
    session.goTo("A1"); session.copySelection(); session.goTo("C3");
    expect(session.snapshot().clipboardOverlayVisible).toBe(true);
    const before = session.snapshot().workbook.document();
    expect((await session.execute({kind: "session.shiftSelectionCells", axis, operation: "delete"})).status).toBe("committed");
    const after = session.snapshot().workbook.document();
    expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    expect(session.exportClipboardDocuments()).toEqual(clipboard);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.exportClipboardDocuments()).toEqual(clipboard);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    expect(session.exportClipboardDocuments()).toEqual(clipboard);
    session.goTo("A1"); session.copySelection(); session.goTo("C3");
    const pending = session.execute({kind: "session.shiftSelectionCells", axis, operation: "insert"});
    session.goTo("A1"); session.copySelection();
    expect((await pending).status).toBe("committed");
    expect(session.snapshot().clipboardOverlayVisible).toBe(true);
    expect(session.exportClipboardDocuments()).toEqual(clipboard);
  } finally {session.dispose();}
});

it("retains the copied outline and payload when a shift is rejected", async () => {
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  try {
    session.goTo("B3"); await session.pasteText("keep"); session.copySelection(); session.goTo("B2");
    const before = session.snapshot(), clipboard = session.exportClipboardDocuments();
    expect(before.clipboardOverlayVisible).toBe(true);
    expect((await session.execute({kind: "session.shiftSelectionCells", axis: "row", operation: "insert"})).status).toBe("rejected");
    expect(session.snapshot()).toBe(before);
    expect(session.exportClipboardDocuments()).toEqual(clipboard);
  } finally {session.dispose();}
});
