import { expect, it, vi } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { createWorkbookGridFrame, hitTestWorkbookGridCell } from "../workbook-grid-frame";
import { createWorkbookGridViewport } from "../workbook-grid-viewport";
const viewport = {width: 600, height: 300, scrollLeft: 0, scrollTop: 0};
function setup() {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  const errors = vi.fn(), scroll = createWorkbookGridViewport(viewport, errors);
  const frame = () => createWorkbookGridFrame(session.snapshot(), scroll.snapshot());
  scroll.reconcile(frame());
  return {session, errors, scroll, frame};
}
it("owns immutable scroll snapshots and normalizes pixel, line, page and shift wheel movement", () => {
  const {session, scroll} = setup(), before = scroll.snapshot();
  scroll.wheel({deltaX: 25, deltaY: 40});
  expect(scroll.snapshot()).toMatchObject({scrollLeft: 25, scrollTop: 40});
  scroll.wheel({deltaX: 0, deltaY: 2, deltaMode: "line", shiftKey: true});
  expect(scroll.snapshot()).toMatchObject({scrollLeft: 105, scrollTop: 40});
  scroll.wheel({deltaX: 0, deltaY: 1, deltaMode: "page"});
  expect(scroll.snapshot().scrollTop).toBe(310);
  expect(before).toEqual(viewport); expect(Object.isFrozen(scroll.snapshot())).toBe(true);
  const current = scroll.snapshot(); expect(scroll.wheel({deltaX: NaN, deltaY: 0})).toBe(false);
  expect(scroll.snapshot()).toBe(current); session.dispose();
});
it("clamps at limits and reconciles dimensions without publishing unchanged state", () => {
  const {session, scroll, frame} = setup(), listener = vi.fn(); scroll.subscribe(listener);
  const initial = frame();
  scroll.wheel({deltaX: 1e9, deltaY: 1e9});
  expect(scroll.snapshot().scrollLeft).toBe(initial.scrollbarModel.horizontal!.maxScroll);
  expect(scroll.snapshot().scrollTop).toBe(initial.scrollbarModel.vertical!.maxScroll);
  const before = scroll.snapshot(); scroll.wheel({deltaX: 1e9, deltaY: 1e9});
  expect(scroll.snapshot()).toBe(before); expect(listener).toHaveBeenCalledTimes(1);
  scroll.syncViewport({...scroll.snapshot(), width: 10000, height: 10000}); scroll.reconcile(frame());
  expect(scroll.snapshot()).toMatchObject({scrollLeft: 0, scrollTop: 0}); session.dispose();
});
it("drags scrollbar thumbs by pointer identity and pages on track clicks", () => {
  const {session, scroll, frame} = setup();
  const vertical = frame().scrollbarModel.vertical!, point = {x: vertical.thumb.left + 3, y: vertical.thumb.top + 3};
  expect(scroll.beginScrollbarPointer(4, point)).toBe(true);
  expect(scroll.moveScrollbarPointer(5, {x: point.x, y: point.y + 100})).toBe(false);
  expect(scroll.moveScrollbarPointer(4, {x: point.x, y: point.y + 100})).toBe(true);
  const dragged = scroll.snapshot().scrollTop; expect(dragged).toBeGreaterThan(100);
  scroll.reconcile(frame());
  scroll.moveScrollbarPointer(4, point); expect(scroll.snapshot().scrollTop).toBe(0);
  expect(scroll.endScrollbarPointer(4)).toBe(true);
  expect(scroll.moveScrollbarPointer(4, {x: point.x, y: 200})).toBe(false);
  expect(scroll.beginScrollbarPointer(5, {x: point.x, y: 200})).toBe(true);
  expect(scroll.snapshot().scrollTop).toBe(270);
  expect(hitTestWorkbookGridCell(frame(), point)).toBeNull();
  expect(hitTestWorkbookGridCell(frame(), {x: 599, y: 299})).toBeNull(); session.dispose();
});
it("cancels scrollbar dragging on layout changes and isolates observers", async () => {
  const {session, errors, scroll, frame} = setup();
  const vertical = frame().scrollbarModel.vertical!, point = {x: vertical.thumb.left + 3, y: vertical.thumb.top + 3};
  scroll.beginScrollbarPointer(4, point);
  await session.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 50}]});
  scroll.reconcile(frame()); expect(scroll.moveScrollbarPointer(4, {x: point.x, y: 200})).toBe(false);
  scroll.subscribe(() => {throw new Error("observer");}); const listener = vi.fn(); scroll.subscribe(listener);
  expect(() => scroll.wheel({deltaX: 0, deltaY: 10})).not.toThrow();
  expect(errors).toHaveBeenCalledTimes(1); expect(listener).toHaveBeenCalledTimes(1); session.dispose();
});

it("preserves local scrolling on host resize while accepting explicit host scroll changes", () => {
  const {session, scroll, frame} = setup();
  scroll.wheel({deltaX: 100, deltaY: 240});
  scroll.syncViewport({...viewport, width: 500}); scroll.reconcile(frame());
  expect(scroll.snapshot()).toMatchObject({width: 500, scrollLeft: 100, scrollTop: 240});
  scroll.syncViewport({...viewport, width: 500, scrollTop: 60}); scroll.reconcile(frame());
  expect(scroll.snapshot()).toMatchObject({scrollLeft: 100, scrollTop: 60}); session.dispose();
});

it("reveals navigation focus beyond viewport edges and leaves manual scroll alone", () => {
  const {session, scroll, frame} = setup();
  for (let index = 0; index < 15; index++) session.navigate("down", true);
  scroll.reconcile(frame());
  expect(scroll.snapshot().scrollTop).toBeGreaterThan(0);
  const focus = frame().selectionFocusRect!, current = scroll.snapshot();
  expect(focus.top + focus.height - current.scrollTop).toBeLessThanOrEqual(current.height - 24 - 12);
  expect(session.snapshot().selection.activeCell.row).toBe(0);
  scroll.wheel({deltaX: 0, deltaY: 500}); const manual = scroll.snapshot();
  scroll.reconcile(frame()); expect(scroll.snapshot()).toBe(manual);
  session.navigate("up", true); scroll.reconcile(frame());
  expect(scroll.snapshot().scrollTop).toBeLessThan(manual.scrollTop);
  session.dispose();
});
it("reveals scrollable cells past frozen rows while preserving frozen target offsets", async () => {
  const {session, scroll, frame} = setup();
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 2, cols: 2});
  scroll.reconcile(frame());
  await session.selectCell("sheet-1", {row: 30, col: 15}); scroll.reconcile(frame());
  const moved = scroll.snapshot(); expect(moved.scrollTop).toBeGreaterThan(0); expect(moved.scrollLeft).toBeGreaterThan(0);
  await session.selectCell("sheet-1", {row: 0, col: 0}); scroll.reconcile(frame());
  expect(scroll.snapshot()).toBe(moved);
  session.dispose();
});

it("reveals a newly started edit after manual scrolling without pinning subsequent wheel movement", () => {
  const {session, scroll, frame} = setup();
  scroll.wheel({deltaX: 500, deltaY: 700}); scroll.reconcile(frame());
  session.beginEdit("draft"); scroll.reconcile(frame());
  expect(scroll.snapshot()).toMatchObject({scrollLeft: 0, scrollTop: 0});
  scroll.wheel({deltaX: 0, deltaY: 100}); scroll.reconcile(frame());
  expect(scroll.snapshot().scrollTop).toBe(100); session.dispose();
});

it("restores independent sheet offsets and cancels the previous sheet's thumb drag", async () => {
  const {session, scroll, frame} = setup();
  scroll.wheel({deltaX: 300, deltaY: 480}); scroll.reconcile(frame());
  const first = scroll.snapshot();
  const vertical = frame().scrollbarModel.vertical!;
  scroll.beginScrollbarPointer(5, {x: vertical.thumb.left + 3, y: vertical.thumb.top + 3});
  await session.createSheet("Other"); const otherId = session.snapshot().activeSheetId;
  scroll.reconcile(frame());
  expect(scroll.snapshot()).toMatchObject({scrollLeft: 0, scrollTop: 0});
  expect(scroll.moveScrollbarPointer(5, {x: 590, y: 200})).toBe(false);
  scroll.wheel({deltaX: 100, deltaY: 240}); scroll.reconcile(frame());
  const second = scroll.snapshot(); expect(second.scrollTop).toBe(240); expect(second.scrollLeft).toBe(100);
  session.activateSheet("sheet-1"); scroll.reconcile(frame());
  expect(scroll.snapshot()).toEqual(first);
  // Further frame rebuilds must not reveal the unchanged active cell at A1.
  scroll.reconcile(frame()); expect(scroll.snapshot()).toEqual(first);
  session.activateSheet(otherId); scroll.reconcile(frame());
  expect(scroll.snapshot()).toEqual(second);
  session.dispose();
});

it("clamps restored offsets to resized viewports", async () => {
  const {session, scroll, frame} = setup();
  scroll.wheel({deltaX: 300, deltaY: 480});
  await session.createSheet("Other"); scroll.reconcile(frame());
  scroll.syncViewport({...viewport, width: 10000, height: 10000}); scroll.reconcile(frame());
  session.activateSheet("sheet-1"); scroll.reconcile(frame());
  expect(scroll.snapshot()).toMatchObject({scrollLeft: 0, scrollTop: 0}); session.dispose();
});

it("reveals only the selected header axis and keeps corner selection at the current viewport", async () => {
  const {session, scroll, frame} = setup();
  scroll.wheel({deltaX: 300, deltaY: 480}); scroll.reconcile(frame());
  await session.selectHeader("sheet-1", {kind: "row", index: 1}); scroll.reconcile(frame());
  expect(scroll.snapshot().scrollLeft).toBe(300); expect(scroll.snapshot().scrollTop).toBe(24);
  await session.selectHeader("sheet-1", {kind: "column", index: 1}); scroll.reconcile(frame());
  expect(scroll.snapshot().scrollLeft).toBe(100); expect(scroll.snapshot().scrollTop).toBe(24);
  const before = scroll.snapshot(); await session.selectHeader("sheet-1", {kind: "all"}); scroll.reconcile(frame());
  expect(scroll.snapshot()).toBe(before); session.dispose();
});
