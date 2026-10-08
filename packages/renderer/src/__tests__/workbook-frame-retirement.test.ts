import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Frame contracts must not load the retired workbook engine");});
vi.mock("@msheet/session", () => {throw Error("Frame contracts must use the current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridViewport} from "../workbook-grid-viewport";
import {hitTestWorkbookGridCell} from "../workbook-grid-frame";
import {createGridViewportCanvasModel} from "../grid-viewport-canvas";
const viewport = {width: 260, height: 160, scrollLeft: 0, scrollTop: 0};

it("uses the synced window scrollbar model when updating the renderer model", () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport(viewport, error => {throw error;});
    const frame = scroll.createFrame(session.snapshot()); scroll.reconcile(frame);
    const canvas = createGridViewportCanvasModel({frameModel: frame.frame, scrollbarModel: frame.scrollbarModel, paintCacheKey: "font-v1"});
    expect(canvas.scrollbarModel).toBe(frame.scrollbarModel); expect(canvas.paintCacheKey).toBe("font-v1");
    expect(frame.frame.renderTransaction.viewport).toMatchObject(viewport);
  } finally {session.dispose();}
});
it("creates the default point host from the mounted root and renderer viewport", () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport(viewport, error => {throw error;});
    const frame = scroll.createFrame(session.snapshot()); scroll.reconcile(frame);
    const surface = frame.frame.renderTransaction.sheetSurfaceRect;
    expect(hitTestWorkbookGridCell(frame, {x: surface.left + 12, y: surface.top + 10})).toEqual({row: 0, col: 0});
    scroll.wheel({deltaX: 100, deltaY: 0});
    const scrolled = scroll.createFrame(session.snapshot());
    expect(hitTestWorkbookGridCell(scrolled, {x: surface.left + 12, y: surface.top + 10})).toEqual({row: 0, col: 1});
  } finally {session.dispose();}
});

it("keeps painting and hit testing on the same captured layout across dimension changes", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport(viewport, error => {throw error;});
    const captured = scroll.createFrame(session.snapshot());
    const point = {x: 175, y: 36};
    expect(captured.frame.layout.columnBoundaries).toEqual([0, 100, 200, 300, 400]);
    expect(hitTestWorkbookGridCell(captured, point)).toEqual({row: 0, col: 1});
    await session.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 0, size: 200}]});
    const updated = scroll.createFrame(session.snapshot());
    expect(updated.frame.layout.columnBoundaries).toEqual([0, 200, 300, 400, 500]);
    expect(hitTestWorkbookGridCell(updated, point)).toEqual({row: 0, col: 0});
    expect(hitTestWorkbookGridCell(captured, point)).toEqual({row: 0, col: 1});
    expect(captured.frame.layout.columnBoundaries).toEqual([0, 100, 200, 300, 400]);
  } finally {session.dispose();}
});
