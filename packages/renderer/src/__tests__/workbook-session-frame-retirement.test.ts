import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Session frames must not load the retired workbook engine");});
vi.mock("@msheet/session", () => {throw Error("Session frames must use the current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridViewport} from "../workbook-grid-viewport";
import {hitTestWorkbookGridHeader} from "../workbook-grid-frame";
import {createGridViewportCanvasModel} from "../grid-viewport-canvas";
import {buildGridLayoutMetrics} from "@msheet/grid-layout";
const viewport = {width: 260, height: 160, scrollLeft: 0, scrollTop: 0};

it("derives the renderer model from session and runtime window state", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport(viewport, error => {throw error;});
    const first = scroll.createFrame(session.snapshot()); scroll.reconcile(first);
    expect(first.frame.renderTransaction.viewport).toEqual(viewport);
    expect(first.frame.layout).toEqual(buildGridLayoutMetrics({rows: 4, cols: 4, defaultColumnWidth: 100, defaultRowHeight: 24}));
    const canvas = createGridViewportCanvasModel({frameModel: first.frame, scrollbarModel: first.scrollbarModel, paintCacheKey: "font-v1"});
    expect(canvas.paintCacheKey).toBe("font-v1");
    const publications: unknown[] = [];
    const detach = scroll.subscribe(() => publications.push(scroll.createFrame(session.snapshot())));
    await session.selectCell("sheet-1", {row: 3, col: 3});
    scroll.reconcile(scroll.createFrame(session.snapshot()));
    const next = scroll.createFrame(session.snapshot());
    expect(next.frame.renderTransaction.viewport).toMatchObject({scrollLeft: 190, scrollTop: 0});
    expect(publications).toHaveLength(1);
    expect(next.selectionFocus).toEqual({row: 3, col: 3});
    expect(first.frame.renderTransaction.viewport).toEqual(viewport);
    scroll.reconcile(next); expect(publications).toHaveLength(1); detach();
  } finally {session.dispose();}
});

it("refreshes session-derived renderer models from session invalidation", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport(viewport, error => {throw error;});
    let current = scroll.createFrame(session.snapshot()); scroll.reconcile(current);
    const first = current;
    const refresh = vi.fn(() => {current = scroll.createFrame(session.snapshot()); scroll.reconcile(current);});
    const detach = session.subscribe(refresh);
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 0, size: 150}]},
      {kind: "sheet.ensureGrid", sheetId: "sheet-1", rows: 20, cols: 4},
    ]})).status).toBe("committed");
    expect(refresh).toHaveBeenCalled(); expect(current).not.toBe(first);
    expect(current.frame.layout.width).toBe(450); expect(current.frame.layout.height).toBe(480);
    expect(first.frame.layout.width).toBe(400); expect(first.frame.layout.height).toBe(96);
    expect(scroll.wheel({deltaX: 0, deltaY: 1000})).toBe(true);
    current = scroll.createFrame(session.snapshot());
    expect(current.frame.renderTransaction.viewport.scrollTop).toBeGreaterThan(0);
    const header = hitTestWorkbookGridHeader(current, {x: 100, y: 8});
    expect(header).toEqual({kind: "column", index: 0});
    await session.selectHeader("sheet-1", header!);
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 19, col: 0}}]);
    detach(); refresh.mockClear();
    await session.selectCell("sheet-1", {row: 1, col: 1});
    expect(refresh).not.toHaveBeenCalled();
  } finally {session.dispose();}
});
