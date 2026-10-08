import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Viewport contracts must use the current renderer");});
vi.mock("@msheet/session", () => {throw Error("Viewport contracts must use the current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridViewport} from "../workbook-grid-viewport";

it("scrolls the active cell into view through the runtime", async () => {
  const session = createWorkbookSession({rows: 4, cols: 4}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport({width: 260, height: 160, scrollLeft: 0, scrollTop: 0}, error => {throw error;});
    scroll.reconcile(scroll.createFrame(session.snapshot()));
    const initial = scroll.snapshot(); let changes = 0; scroll.subscribe(() => {changes++;});
    await session.selectCell("sheet-1", {row: 0, col: 0}); scroll.reconcile(scroll.createFrame(session.snapshot()));
    expect(scroll.snapshot()).toBe(initial);
    await session.selectCell("sheet-1", {row: 3, col: 3}); scroll.reconcile(scroll.createFrame(session.snapshot()));
    expect(scroll.snapshot()).toMatchObject({scrollLeft: 190, scrollTop: 0}); expect(changes).toBe(1);
  } finally {session.dispose();}
});
it("follows the selection focus while shift navigation keeps the active cell anchored", async () => {
  const session = createWorkbookSession({rows: 20, cols: 4}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport({width: 260, height: 100, scrollLeft: 0, scrollTop: 0}, error => {throw error;});
    scroll.reconcile(scroll.createFrame(session.snapshot()));
    for (let i = 0; i < 5; i++) await session.navigate("down", true);
    scroll.reconcile(scroll.createFrame(session.snapshot()));
    const first = scroll.snapshot().scrollTop;
    expect(first).toBeGreaterThan(0); expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
    for (let i = 0; i < 5; i++) await session.navigate("down", true);
    scroll.reconcile(scroll.createFrame(session.snapshot()));
    const second = scroll.snapshot(); expect(second.scrollTop).toBeGreaterThan(first);
    expect(session.snapshot().selectionFocus).toEqual({row: 10, col: 0});
    expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
    scroll.reconcile(scroll.createFrame(session.snapshot())); expect(scroll.snapshot()).toBe(second);
  } finally {session.dispose();}
});
it("restores split-pane active lane and scroll positions per worksheet", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport({width: 500, height: 300, scrollLeft: 0, scrollTop: 0}, error => {throw error;});
    const firstOptions = {splitPane: {preference: {horizontalRatio: null, verticalRatio: 0.5}}, splitPaneSheetId: "sheet-1"};
    const reconcile = (options: Parameters<typeof scroll.createFrame>[1]) => {
      scroll.reconcile(scroll.createFrame(session.snapshot(), options)); return scroll.createFrame(session.snapshot(), options);
    };
    reconcile(firstOptions); expect(scroll.activatePane({x: 420, y: 100})).toBe(true);
    scroll.wheel({deltaX: 1000, deltaY: 0});
    const first = reconcile(firstOptions).frame.renderTransaction.splitPane!;
    const position = first.panes.find(pane => pane.id === "right")!.scroll.scrollLeft;
    expect(first.activePaneId).toBe("right"); expect(position).toBeGreaterThan(900);
    await session.createSheet("Sheet2"); reconcile(firstOptions);
    const secondOptions = {splitPane: {preference: {horizontalRatio: null, verticalRatio: null}}, splitPaneSheetId: session.snapshot().activeSheetId};
    expect(reconcile(secondOptions).frame.renderTransaction.splitPane?.enabled).toBe(false);
    session.activateSheet("sheet-1"); reconcile(secondOptions);
    const restored = reconcile(firstOptions).frame.renderTransaction.splitPane!;
    expect(restored.activePaneId).toBe("right");
    expect(restored.panes.find(pane => pane.id === "right")!.scroll.scrollLeft).toBe(position);
    expect(scroll.snapshot().scrollLeft).toBe(position);
  } finally {session.dispose();}
});

it("composes current window geometry and clamps scrolling to exact sheet bounds", () => {
  const session = createWorkbookSession({rows: 5, cols: 5}, error => {throw error;});
  try {
    const viewport = {width: 120, height: 100, scrollLeft: 0, scrollTop: 0};
    const scroll = createWorkbookGridViewport(viewport, error => {throw error;});
    const frame = scroll.createFrame(session.snapshot());
    expect(frame.frame.renderTransaction.viewport).toEqual(viewport);
    expect(frame.scrollbarModel.horizontal?.maxScroll).toBe(430);
    expect(frame.scrollbarModel.vertical?.maxScroll).toBe(44);
    scroll.reconcile(frame);
    scroll.wheel({deltaX: 999, deltaY: 999});
    expect(scroll.snapshot()).toEqual({...viewport, scrollLeft: 430, scrollTop: 44});
    expect(scroll.createFrame(session.snapshot()).frame.renderTransaction.viewport).toEqual(scroll.snapshot());
  } finally {session.dispose();}
});

it("publishes measured host dimensions into the current render transaction", () => {
  const session = createWorkbookSession({rows: 2, cols: 2}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport({width: 0, height: 0, scrollLeft: 0, scrollTop: 0}, error => {throw error;});
    scroll.reconcile(scroll.createFrame(session.snapshot()));
    scroll.syncViewport({width: 180, height: 120, scrollLeft: 0, scrollTop: 0});
    const frame = scroll.createFrame(session.snapshot());
    scroll.reconcile(frame);
    expect(scroll.snapshot()).toEqual({width: 180, height: 120, scrollLeft: 0, scrollTop: 0});
    expect(frame.frame.renderTransaction.viewport).toEqual(scroll.snapshot());
  } finally {session.dispose();}
});

it("clamps to the active split pane while drawing scrollbars across the full root", () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport({width: 500, height: 300, scrollLeft: 0, scrollTop: 0}, error => {throw error;});
    const options = {splitPane: {activePaneId: "bottom-right" as const,
      preference: {horizontalRatio: 0.5, verticalRatio: 0.5}, scrolls: {}}};
    const frame = scroll.createFrame(session.snapshot(), options);
    scroll.reconcile(frame);
    scroll.wheel({deltaX: 9999, deltaY: 9999});
    expect(scroll.snapshot()).toEqual({width: 500, height: 300, scrollLeft: 778, scrollTop: 345});
    const updated = scroll.createFrame(session.snapshot(), options);
    expect(updated.frame.renderTransaction.splitPane?.activePaneId).toBe("bottom-right");
    expect(updated.scrollbarModel.horizontal?.track.width).toBe(488);
    expect(updated.scrollbarModel.vertical?.track.height).toBe(288);
  } finally {session.dispose();}
});

it("accepts host size and scroll snapshots and retains identity for unchanged facts", () => {
  const scroll = createWorkbookGridViewport({width: 0, height: 0, scrollLeft: 0, scrollTop: 0}, error => {throw error;});
  const measured = {width: 320, height: 180, scrollLeft: 48, scrollTop: 96};
  scroll.syncViewport(measured);
  expect(scroll.snapshot()).toEqual(measured);
  const captured = scroll.snapshot();
  const listener = vi.fn(); scroll.subscribe(listener);
  scroll.syncViewport({...measured});
  expect(scroll.snapshot()).toBe(captured);
  expect(listener).not.toHaveBeenCalled();
});

it("clamps explicit host scroll and relative wheel input against real sheet geometry", () => {
  const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport({width: 320, height: 180, scrollLeft: 0, scrollTop: 0}, error => {throw error;});
    const reconcile = () => scroll.reconcile(scroll.createFrame(session.snapshot()));
    reconcile();
    scroll.syncViewport({width: 320, height: 180, scrollLeft: 999, scrollTop: -10}); reconcile();
    expect(scroll.snapshot()).toMatchObject({scrollLeft: 330, scrollTop: 0});
    scroll.syncViewport({width: 320, height: 180, scrollLeft: 300, scrollTop: 120}); reconcile();
    scroll.wheel({deltaX: 80, deltaY: -200});
    expect(scroll.snapshot()).toMatchObject({scrollLeft: 330, scrollTop: 0});
  } finally {session.dispose();}
});

it("reclamps retained scroll after the host viewport grows", () => {
  const session = createWorkbookSession({rows: 12, cols: 6}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport({width: 320, height: 180, scrollLeft: 330, scrollTop: 132}, error => {throw error;});
    scroll.reconcile(scroll.createFrame(session.snapshot()));
    scroll.syncViewport({width: 600, height: 260, scrollLeft: 330, scrollTop: 132});
    scroll.reconcile(scroll.createFrame(session.snapshot()));
    expect(scroll.snapshot()).toEqual({width: 600, height: 260, scrollLeft: 50, scrollTop: 52});
    expect(scroll.createFrame(session.snapshot()).frame.renderTransaction.viewport).toEqual(scroll.snapshot());
  } finally {session.dispose();}
});

it("uses live scroll for wheel input and ignores movement that leaves scroll unchanged", () => {
  const session = createWorkbookSession({rows: 50, cols: 12}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport({width: 320, height: 180, scrollLeft: 20, scrollTop: 30}, error => {throw error;});
    scroll.reconcile(scroll.createFrame(session.snapshot()));
    const listener = vi.fn(); scroll.subscribe(listener);
    expect(scroll.wheel({deltaX: 12, deltaY: 48})).toBe(true);
    expect(scroll.snapshot()).toMatchObject({scrollLeft: 32, scrollTop: 78});
    expect(listener).toHaveBeenCalledTimes(1);
    const captured = scroll.snapshot();
    expect(scroll.wheel({deltaX: 0, deltaY: 0})).toBe(false);
    expect(scroll.snapshot()).toBe(captured);
    expect(listener).toHaveBeenCalledTimes(1);
  } finally {session.dispose();}
});

it("owns exact scrollbar geometry and measures thumb movement from the drag origin", () => {
  const session = createWorkbookSession({rows: 50, cols: 12}, error => {throw error;});
  try {
    const scroll = createWorkbookGridViewport({width: 320, height: 180, scrollLeft: 200, scrollTop: 100}, error => {throw error;});
    const frame = scroll.createFrame(session.snapshot()); scroll.reconcile(frame);
    expect(frame.scrollbarModel.horizontal?.axis).toBe("horizontal");
    expect(frame.scrollbarModel.vertical?.axis).toBe("vertical");
    expect(frame.scrollbarModel.corner).toEqual({height: 12, left: 308, top: 168, width: 12});
    const thumb = frame.scrollbarModel.horizontal!.thumb;
    const origin = {x: thumb.left + 3, y: thumb.top + 3};
    expect(scroll.beginScrollbarPointer(7, origin)).toBe(true);
    expect(scroll.moveScrollbarPointer(7, {x: origin.x + 20, y: origin.y})).toBe(true);
    // 1,250px sheet plus header content is mapped onto a 308px track.
    expect(scroll.snapshot().scrollLeft).toBeCloseTo(200 + 20 * 1250 / 308);
    expect(scroll.snapshot().scrollTop).toBe(100);
    scroll.reconcile(scroll.createFrame(session.snapshot()));
    expect(scroll.moveScrollbarPointer(7, origin)).toBe(true);
    expect(scroll.snapshot()).toMatchObject({scrollLeft: 200, scrollTop: 100});
    expect(scroll.endScrollbarPointer(7)).toBe(true);
    expect(scroll.moveScrollbarPointer(7, {x: origin.x + 20, y: origin.y})).toBe(false);
  } finally {session.dispose();}
});

it("reveals a target beside frozen panes using the measured viewport and scrollbar space", async () => {
  const session = createWorkbookSession({rows: 50, cols: 12}, error => {throw error;});
  try {
    await session.execute({kind: "workbook.batch", commands: [
      {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "row", writes: [{index: 0, size: 32}, {index: 8, size: 40}]},
      {kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 3, size: 80}]},
      {kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 2, cols: 1},
    ]});
    await session.selectCell("sheet-1", {row: 8, col: 3});
    for (const [width, height, scrollLeft, scrollTop] of [[320, 180, 122, 96], [500, 300, 0, 0]]) {
      const scroll = createWorkbookGridViewport({width, height, scrollLeft: 0, scrollTop: 0}, error => {throw error;});
      const frame = scroll.createFrame(session.snapshot());
      expect(frame.selectionFocusRect).toMatchObject({left: 300, top: 200, width: 80, height: 40});
      scroll.reconcile(frame);
      expect(scroll.snapshot()).toEqual({width, height, scrollLeft, scrollTop});
    }
  } finally {session.dispose();}
});
