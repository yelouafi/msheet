import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridViewport} from "../workbook-grid-viewport";

it("reveals an initially selected offscreen cell and keeps repeated frames stable", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  try {
    await session.selectCell("sheet-1", {row: 3, col: 3});
    const scroll = createWorkbookGridViewport({width: 260, height: 160, scrollLeft: 0, scrollTop: 0}, error => {throw error;});
    const initial = scroll.createFrame(session.snapshot()); scroll.reconcile(initial);
    expect(scroll.snapshot().scrollLeft).toBe(190);
    expect(scroll.snapshot().scrollTop).toBe(0);
    const visible = scroll.createFrame(session.snapshot()), rect = visible.selectionFocusRect!;
    expect(rect.left + rect.width - scroll.snapshot().scrollLeft).toBeLessThanOrEqual(260 - visible.frame.renderTransaction.sheetSurfaceRect.left - (visible.scrollbarModel.vertical ? visible.scrollbarModel.thickness : 0));
    const before = scroll.snapshot(); scroll.reconcile(visible); expect(scroll.snapshot()).toBe(before);
  } finally {session.dispose();}
});
it.each([{width: 260, height: 0}, {width: 0, height: 160}, {width: 1, height: 1}])("defers reveal while the measured viewport has no cell area: %j", async size => {
  const session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport({...size, scrollLeft: 0, scrollTop: 0}, error => {throw error;});
    scroll.reconcile(scroll.createFrame(session.snapshot()));
    await session.selectCell("sheet-1", {row: 3, col: 3}); scroll.reconcile(scroll.createFrame(session.snapshot()));
    expect(scroll.snapshot()).toMatchObject({scrollLeft: 0, scrollTop: 0});
    scroll.syncViewport({...scroll.snapshot(), width: 260, height: 160}); scroll.reconcile(scroll.createFrame(session.snapshot()));
    expect(scroll.snapshot().scrollLeft).toBe(190); expect(scroll.snapshot().scrollTop).toBe(0);
  } finally {session.dispose();}
});

it("preserves an explicitly supplied initial scroll position", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  try {
    await session.selectCell("sheet-1", {row: 3, col: 3});
    const scroll = createWorkbookGridViewport({width: 260, height: 160, scrollLeft: 70, scrollTop: 0}, error => {throw error;});
    scroll.reconcile(scroll.createFrame(session.snapshot()));
    expect(scroll.snapshot().scrollLeft).toBe(70);
  } finally {session.dispose();}
});
