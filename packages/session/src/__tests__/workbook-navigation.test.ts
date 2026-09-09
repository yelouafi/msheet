import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
const sheetId = "sheet-1";
it("extends and shrinks around a fixed anchor without changing workbook/history", () => {
  const session = createWorkbookSession({ rows: 10, cols: 10 }, () => {});
  session.goTo("C3"); const before = session.snapshot();
  session.navigate("left", true); session.navigate("up", true);
  expect(session.snapshot().selection).toEqual({ activeCell: { row: 2, col: 2 }, ranges: [{ start: { row: 2, col: 2 }, end: { row: 1, col: 1 } }] });
  session.navigate("right", true); session.navigate("down", true);
  expect(session.snapshot().selection.ranges[0].end).toEqual({ row: 2, col: 2 });
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  session.beginEdit("draft"); const editing = session.snapshot(); session.navigate("down"); expect(session.snapshot()).toBe(editing);
  session.dispose();
});
it("skips hidden axes and collapsed outlines and stops at a fully hidden tail", async () => {
  const session = createWorkbookSession({ rows: 10, cols: 10 }, () => {});
  await session.execute({ kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{ index: 1, hidden: true }] });
  await session.execute({ kind: "outline.create", sheetId, axis: "row", start: 3, end: 9, collapsed: true });
  await session.execute({ kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{ index: 1, hidden: true }] });
  session.navigate("down"); expect(session.snapshot().selection.activeCell.row).toBe(2);
  session.navigate("down"); expect(session.snapshot().selection.activeCell.row).toBe(2);
  session.navigate("right"); expect(session.snapshot().selection.activeCell.col).toBe(2);
  session.navigate("up"); expect(session.snapshot().selection.activeCell.row).toBe(0);
  session.dispose();
});
it("crosses merged cells and shrinks a Shift selection back across a merge", async () => {
  const session = createWorkbookSession({ rows: 10, cols: 10 }, () => {});
  await session.execute({ kind: "cells.merge", sheetId, range: { start: { row: 0, col: 1 }, end: { row: 1, col: 2 } }, mode: "all", coveredContent: "reject" });
  session.navigate("right", true);
  expect(session.snapshot().selection.ranges[0]).toEqual({ start: { row: 0, col: 0 }, end: { row: 1, col: 2 } });
  session.navigate("left", true);
  expect(session.snapshot().selection.ranges[0]).toEqual({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } });
  session.navigate("right"); session.navigate("right");
  expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 3 });
  session.dispose();
});
it("does not reuse an extent after observer navigation", () => {
  const session = createWorkbookSession({ rows: 10, cols: 10 }, () => {});
  const off = session.subscribe(() => { off(); session.goTo("F6"); });
  session.navigate("right", true); session.navigate("down", true);
  expect(session.snapshot().selection.ranges[0]).toEqual({ start: { row: 5, col: 5 }, end: { row: 6, col: 5 } });
  session.dispose();
});

it("commits directional edit completion once across a merge and hidden rows", async () => {
  const session = createWorkbookSession({ rows: 10, cols: 10 }, () => {});
  await session.execute({ kind: "cells.merge", sheetId, range: { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }, mode: "all", coveredContent: "reject" });
  await session.execute({ kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{ index: 2, hidden: true }] });
  session.beginEdit("15");
  const completed: number[] = [];
  session.subscribe(snapshot => { if (!snapshot.editing) completed.push(snapshot.selection.activeCell.row); });
  const first = session.commitEditAndNavigate("down"), duplicate = session.commitEditAndNavigate("down");
  expect(await duplicate).toBeNull(); expect((await first)?.status).toBe("committed");
  expect(completed).toEqual([3]);
  expect(session.snapshot().workbook.cell(sheetId, { row: 0, col: 0 })?.input).toBe("15");
  await session.undo(); expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
  session.dispose();
});
it("does not overwrite newer navigation or drafts after directional commit submission", async () => {
  const session = createWorkbookSession({ rows: 10, cols: 10 }, () => {});
  session.beginEdit("15");
  const pending = session.commitEditAndNavigate("right");
  session.goTo("F6"); session.beginEdit("new draft");
  await pending;
  expect(session.snapshot().selection.activeCell).toEqual({ row: 5, col: 5 });
  expect(session.snapshot().editing?.input).toBe("new draft");
  session.dispose();
});
it("keeps a stale edit and selection unchanged on directional rejection", async () => {
  const session = createWorkbookSession({ rows: 10, cols: 10 }, () => {});
  session.beginEdit("15");
  await session.execute({ kind: "cells.write", sheetId, writes: [{ row: 0, col: 0, input: "99" }] });
  expect((await session.commitEditAndNavigate("down"))?.status).toBe("rejected");
  expect(session.snapshot().selection.activeCell).toEqual({ row: 0, col: 0 });
  expect(session.snapshot().editing?.status).toBe("editing");
  expect(session.snapshot().editing?.input).toBe("15");
  session.dispose();
});
