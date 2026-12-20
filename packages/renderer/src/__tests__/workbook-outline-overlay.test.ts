import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookGridFrame, hitTestWorkbookGridHeader} from "../workbook-grid-frame";
import {getWorkbookHeaderResizeCursor} from "../workbook-header-resize";
const sheetId = "sheet-1", viewport = {width: 650, height: 350, scrollLeft: 0, scrollTop: 0};

it("reserves gutters and binds row/column geometry to captured session commands", async () => {
  const session = createWorkbookSession({rows: 40, cols: 20}, () => {});
  for (const axis of ["row", "column"] as const)
    await session.execute({kind: "outline.create", sheetId, axis, start: 1, end: 3, collapsed: false});
  const snapshot = session.snapshot(), frame = createWorkbookGridFrame(snapshot, viewport);
  expect(frame.frame.renderTransaction.chrome).toMatchObject({rowHeaderWidth: 86, columnHeaderHeight: 60, rowOutlineGutterWidth: 36, columnOutlineGutterHeight: 36});
  expect(frame.outlines.controls).toHaveLength(2); expect(frame.outlines.levelControls).toHaveLength(4);
  for (const control of frame.outlines.controls) {
    expect(control.rect.left).toBeGreaterThanOrEqual(0); expect(control.rect.top).toBeGreaterThanOrEqual(0);
    expect(control.command).toMatchObject({kind: "session.setOutlineCollapsed", sheetId, expectedRevision: snapshot.workbook.revision});
    expect(control.axis === "row" ? control.rect.left + control.rect.width <= 36 : control.rect.top + control.rect.height <= 36).toBe(true);
    const point = {x: control.rect.left + 7, y: control.rect.top + 7};
    expect(hitTestWorkbookGridHeader(frame, point)).toBeNull(); expect(getWorkbookHeaderResizeCursor(frame, point)).toBeUndefined();
  }
  expect(frame.outlines.controls[1]).toMatchObject({startLabel: "B", endLabel: "D"});
  expect(hitTestWorkbookGridHeader(frame, {x: 40, y: 85})).toEqual({kind: "row", index: 1});
  await session.execute(frame.outlines.controls[0].command);
  const next = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(next.outlines.controls[0].collapsed).toBe(true);
  expect(frame.outlines.controls[0].collapsed).toBe(false);
  expect(await session.execute(frame.outlines.controls[1].command)).toMatchObject({status: "rejected", code: "staleRevision"});
  session.dispose();
});
it("keeps frozen controls stationary while scrolling and suppresses children of collapsed groups", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  for (const [start, end] of [[0, 1], [3, 9], [4, 5]])
    await session.execute({kind: "outline.create", sheetId, axis: "row", start, end, collapsed: false});
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 2, cols: 1});
  await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 150});
  const snapshot = session.snapshot(), first = createWorkbookGridFrame(snapshot, {...viewport, height: 500});
  const scrolled = createWorkbookGridFrame(snapshot, {...viewport, height: 500, scrollTop: 120, scrollLeft: 50});
  expect(scrolled.outlines.controls[0].rect).toEqual(first.outlines.controls[0].rect);
  expect(scrolled.outlines.controls.find(control => control.groupId === "outline-2")?.rect.top)
    .toBeLessThan(first.outlines.controls.find(control => control.groupId === "outline-2")!.rect.top);
  await session.execute(first.outlines.controls.find(control => control.groupId === "outline-2")!.command);
  const collapsed = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(collapsed.outlines.controls.map(control => control.groupId)).toEqual(["outline-1", "outline-2"]);
  expect(collapsed.outlines.levelControls.filter(control => control.axis === "row")).toHaveLength(3);
  expect(collapsed.outlines.brackets.some(bracket => bracket.groupId === "outline-3")).toBe(false);
  session.dispose();
});
it("omits hidden headings and disables editing/protected outline controls", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "outline.create", sheetId, axis: "row", start: 1, end: 3, collapsed: false});
  const hidden = createWorkbookGridFrame(session.snapshot(), viewport, {chrome: {rowHeaderWidth: 0, columnHeaderHeight: 0}});
  expect(hidden.outlines).toEqual({brackets: [], controls: [], levelControls: []});
  expect(hidden.frame.renderTransaction.sheetSurfaceRect).toMatchObject({left: 0, top: 0});
  session.beginEdit(); const editing = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(editing.outlines.controls).toHaveLength(1);
  expect(editing.outlines.controls.every(control => !control.enabled)).toBe(true); session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  expect(createWorkbookGridFrame(session.snapshot(), viewport).outlines.levelControls).toHaveLength(2);
  expect(createWorkbookGridFrame(session.snapshot(), viewport).outlines.levelControls.every(control => !control.enabled)).toBe(true); session.dispose();
});
