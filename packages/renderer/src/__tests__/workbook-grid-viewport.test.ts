import { expect, it, vi } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { createWorkbookGridFrame, hitTestWorkbookGridCell } from "../workbook-grid-frame";
import { createWorkbookGridViewport } from "../workbook-grid-viewport";
const viewport = {width: 600, height: 300, scrollLeft: 0, scrollTop: 0};
it("anchors row 2000 through zoom out and back when the old offset exceeds the smaller scroll extent", async () => {
  const session = createWorkbookSession({rows: 3000, cols: 20}, () => {});
  const scroll = createWorkbookGridViewport({...viewport, scrollTop: 48006}, () => {});
  const frame = () => scroll.createFrame(session.snapshot());
  const leading = () => {
    const current = frame(), surface = current.frame.renderTransaction.sheetSurfaceRect;
    expect(current.frame.renderTransaction.cellPanes).toHaveLength(1);
    return hitTestWorkbookGridCell(current, {x: surface.left + 0.01, y: surface.top + 0.01});
  };
  try {
    scroll.reconcile(frame());
    expect(leading()).toEqual({row: 2000, col: 0});
    await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 50});
    expect(frame().scrollbarModel.vertical!.maxScroll).toBeLessThan(48006);
    scroll.reconcile(frame());
    expect(scroll.snapshot().scrollTop).toBe(24003);
    expect(leading()).toEqual({row: 2000, col: 0});
    await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 100});
    scroll.reconcile(frame());
    expect(scroll.snapshot().scrollTop).toBe(48006);
    expect(leading()).toEqual({row: 2000, col: 0});
  } finally {session.dispose();}
});
function setup() {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  const errors = vi.fn(), scroll = createWorkbookGridViewport(viewport, errors);
  const frame = () => createWorkbookGridFrame(session.snapshot(), scroll.snapshot());
  scroll.reconcile(frame());
  return {session, errors, scroll, frame};
}
it("publishes to a listener snapshot and honors unsubscribe on subsequent changes", () => {
  const {session, scroll} = setup();
  const calls: string[] = [];
  const unsubscribeFirst = scroll.subscribe(() => { calls.push("first"); unsubscribeSecond(); });
  const unsubscribeSecond = scroll.subscribe(() => { calls.push("second"); });
  scroll.wheel({deltaX: 0, deltaY: 10});
  expect(calls).toEqual(["first", "second"]);
  scroll.wheel({deltaX: 0, deltaY: 10});
  expect(calls).toEqual(["first", "second", "first"]);
  unsubscribeFirst();
  scroll.wheel({deltaX: 0, deltaY: 10});
  expect(calls).toEqual(["first", "second", "first"]);
  session.dispose();
});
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

function splitSetup() {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  const scroll = createWorkbookGridViewport({...viewport, height: 600}, () => {});
  let options = {splitPane: {preference: {horizontalRatio: 0.5 as number | null, verticalRatio: 0.5 as number | null}}};
  const frame = () => scroll.createFrame(session.snapshot(), options);
  const reconcile = () => {scroll.reconcile(frame()); return frame();};
  const activate = (id: string) => {
    const pane = frame().frame.renderTransaction.splitPane!.panes.find(pane => pane.id === id)!;
    scroll.activatePane({x: pane.rect.left + 10, y: pane.rect.top + 10});
    return reconcile();
  };
  reconcile();
  return {session, scroll, frame, reconcile, activate, setPreference: (horizontalRatio: number | null, verticalRatio: number | null) => {
    options = {splitPane: {preference: {horizontalRatio, verticalRatio}}}; return reconcile();
  }};
}

it("owns pane activation and shares scrolling only along aligned pane axes", () => {
  const {session, scroll, frame, reconcile, activate} = splitSetup();
  const before = frame().frame.renderTransaction.splitPane!;
  activate("bottom-right");
  scroll.wheel({deltaX: 40, deltaY: 60});
  const split = reconcile().frame.renderTransaction.splitPane!;
  const position = (model: typeof split, id: string) => model.panes.find(pane => pane.id === id)!.scroll;
  expect(split.activePaneId).toBe("bottom-right");
  expect(position(split, "top-left")).toEqual(position(before, "top-left"));
  expect(position(split, "top-right").scrollLeft).toBe(position(before, "top-right").scrollLeft + 40);
  expect(position(split, "top-right").scrollTop).toBe(position(before, "top-right").scrollTop);
  expect(position(split, "bottom-left").scrollTop).toBe(position(before, "bottom-left").scrollTop + 60);
  expect(position(split, "bottom-left").scrollLeft).toBe(position(before, "bottom-left").scrollLeft);
  const old = scroll.snapshot(); activate("top-left");
  expect(scroll.snapshot()).toMatchObject({scrollLeft: 0, scrollTop: 0});
  activate("bottom-right"); expect(scroll.snapshot()).toEqual(old);
  expect(scroll.activatePane({x: NaN, y: 20})).toBe(false);
  expect(position(before, "bottom-right")).not.toEqual(position(split, "bottom-right"));
  session.dispose();
});

it("reveals navigation and editors inside the active pane without moving the opposite corner", async () => {
  const {session, scroll, frame, reconcile, activate} = splitSetup();
  activate("bottom-right");
  const before = frame().frame.renderTransaction.splitPane!.panes[0].scroll;
  await session.selectCell("sheet-1", {row: 70, col: 20});
  const next = reconcile();
  const pane = next.frame.renderTransaction.cellPanes.find(pane => pane.splitPaneId === "bottom-right")!;
  const target = next.selectionFocusRect!;
  expect(target.left).toBeGreaterThanOrEqual(pane.sheetViewport.left);
  expect(target.top).toBeGreaterThanOrEqual(pane.sheetViewport.top);
  expect(target.left + target.width).toBeLessThanOrEqual(pane.sheetViewport.left + pane.sheetViewport.width);
  expect(target.top + target.height).toBeLessThanOrEqual(pane.sheetViewport.top + pane.sheetViewport.height);
  expect(next.frame.renderTransaction.splitPane!.panes[0].scroll).toEqual(before);
  scroll.wheel({deltaX: -1000, deltaY: -1000}); reconcile();
  session.beginEdit("draft"); reconcile();
  expect(scroll.snapshot().scrollTop).toBeGreaterThan(1000);
  session.dispose();
});

it("retains pane positions through ratio changes and sheet switches, and resets topology from the active scroll", async () => {
  const {session, scroll, reconcile, activate, setPreference} = splitSetup();
  activate("bottom-right"); scroll.wheel({deltaX: 80, deltaY: 120});
  const first = reconcile().frame.renderTransaction.splitPane!;
  const resized = setPreference(0.4, 0.6).frame.renderTransaction.splitPane!;
  expect(resized.panes.map(pane => pane.scroll)).toEqual(first.panes.map(pane => pane.scroll));
  const position = scroll.snapshot();
  await session.createSheet("Other"); reconcile(); activate("top-right"); scroll.wheel({deltaX: 150, deltaY: 60}); reconcile();
  session.activateSheet("sheet-1");
  expect(reconcile().frame.renderTransaction.splitPane!.activePaneId).toBe("bottom-right");
  expect(scroll.snapshot()).toEqual(position);
  const removed = setPreference(null, null);
  expect(removed.frame.renderTransaction.splitPane?.enabled).toBe(false);
  expect(scroll.snapshot()).toEqual(position);
  const restored = setPreference(null, 0.5).frame.renderTransaction.splitPane!;
  expect(restored.activePaneId).toBe("left");
  expect(restored.panes[0].scroll).toEqual({scrollLeft: position.scrollLeft, scrollTop: position.scrollTop});
  session.dispose();
});

it("scrolls normally while freezing suppresses a split and resumes retained pane positions", async () => {
  const {session, scroll, reconcile, activate} = splitSetup();
  activate("bottom-right"); scroll.wheel({deltaX: 80, deltaY: 120}); reconcile();
  const before = scroll.snapshot();
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 1}); reconcile();
  scroll.wheel({deltaX: 50, deltaY: 70}); const frozen = scroll.snapshot();
  expect(reconcile().frame.renderTransaction.splitPane?.enabled).toBe(false);
  expect(scroll.snapshot()).toEqual(frozen);
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 0, cols: 0}); reconcile();
  expect(scroll.snapshot()).toEqual(before);
  session.dispose();
});

it("autoscrolls a selection at its active pane edge using the new sheet coordinates", () => {
  const {session, scroll, reconcile} = splitSetup();
  const first = reconcile(), pane = first.frame.renderTransaction.cellPanes[0];
  const point = {x: pane.viewportRect.left + pane.viewportRect.width + 50, y: pane.viewportRect.top + pane.viewportRect.height + 50};
  const next = scroll.dragSelection(point, "both", 50)!;
  expect(next.scrolling).toBe(true);
  expect(next.scroll.scrollLeft).toBeGreaterThan(0); expect(next.scroll.scrollTop).toBeGreaterThan(0);
  const frame = reconcile(), rect = pane.viewportRect;
  expect(next.cell).toEqual(hitTestWorkbookGridCell(frame, {x: rect.left + rect.width - 0.01, y: rect.top + rect.height - 0.01}));
  expect(frame.frame.renderTransaction.splitPane!.panes.find(pane => pane.id === "bottom-right")!.scroll)
    .toEqual(first.frame.renderTransaction.splitPane!.panes.find(pane => pane.id === "bottom-right")!.scroll);
  session.dispose();
});

it("keeps pane activation valid when only one split axis fits after resizing", () => {
  const {session, scroll, reconcile, activate} = splitSetup();
  activate("bottom-right");
  scroll.syncViewport({...viewport, width: 180, height: 600});
  const narrow = reconcile();
  expect(narrow.frame.renderTransaction.splitPane!.panes.map(pane => pane.id)).toEqual(["top", "bottom"]);
  activate("bottom"); scroll.wheel({deltaX: 100, deltaY: 100});
  const moved = scroll.snapshot(); reconcile();
  expect(scroll.snapshot()).toEqual(moved);
  scroll.syncViewport({...viewport, width: 600, height: 600});
  const wide = reconcile();
  expect(wide.frame.renderTransaction.splitPane!.panes.some(pane => pane.id === wide.frame.renderTransaction.splitPane!.activePaneId)).toBe(true);
  session.dispose();
});

it("retains split scroll and active pane when sheet options arrive after the session", async () => {
  const {session, scroll, reconcile, activate} = splitSetup();
  activate("bottom-right"); scroll.wheel({deltaX: 80, deltaY: 120});
  const before = reconcile().frame.renderTransaction.splitPane!;
  const position = scroll.snapshot();
  const firstOptions = {splitPaneSheetId: "sheet-1", splitPane: {preference: {horizontalRatio: 0.5, verticalRatio: 0.5}}};
  await session.createSheet("Other");
  const otherOptions = {splitPaneSheetId: session.snapshot().activeSheetId, splitPane: {preference: {horizontalRatio: null, verticalRatio: null}}};
  scroll.reconcile(scroll.createFrame(session.snapshot(), firstOptions));
  scroll.reconcile(scroll.createFrame(session.snapshot(), otherOptions));
  session.activateSheet("sheet-1");
  scroll.reconcile(scroll.createFrame(session.snapshot(), otherOptions));
  scroll.reconcile(scroll.createFrame(session.snapshot(), firstOptions));
  const restored = scroll.createFrame(session.snapshot(), firstOptions).frame.renderTransaction.splitPane!;
  expect(restored.activePaneId).toBe("bottom-right");
  expect(restored.panes.map(pane => pane.scroll)).toEqual(before.panes.map(pane => pane.scroll));
  expect(scroll.snapshot()).toEqual(position);
  // Explicit removal for this sheet still clears its pane state.
  scroll.reconcile(scroll.createFrame(session.snapshot(), {...otherOptions, splitPaneSheetId: "sheet-1"}));
  scroll.reconcile(scroll.createFrame(session.snapshot(), firstOptions));
  expect(scroll.createFrame(session.snapshot(), firstOptions).frame.renderTransaction.splitPane!.activePaneId).toBe("top-left");
  session.dispose();
});

it.each(["ordinary", "frozen", "split"])("anchors each %s pane and a live editor at the same cell and fraction across zoom", async mode => {
  const session = createWorkbookSession({rows: 1000, cols: 100}, () => {});
  const scroll = createWorkbookGridViewport({...viewport, width: 1200, height: 600, scrollLeft: 1012.5, scrollTop: 2406}, () => {});
  const options = mode === "split" ? {splitPane: {preference: {horizontalRatio: 0.5, verticalRatio: 0.5},
    scrolls: {"top-left": {scrollLeft: 1012.5, scrollTop: 2406}, "top-right": {scrollLeft: 2012.5, scrollTop: 2406},
      "bottom-left": {scrollLeft: 1012.5, scrollTop: 3606}, "bottom-right": {scrollLeft: 2012.5, scrollTop: 3606}}}} : {};
  const frame = () => scroll.createFrame(session.snapshot(), options);
  try {
    if (mode === "frozen") await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 2, cols: 2});
    scroll.reconcile(frame());
    // The editor is within the leading pane, leaving enough room at 200%.
    await session.selectCell("sheet-1", {row: mode === "frozen" ? 105 : 103, col: mode === "frozen" ? 13 : 11});
    scroll.reconcile(frame()); session.beginEdit("ongoing draft"); scroll.reconcile(frame());
    const before = frame(), editing = session.snapshot().editing;
    expect(before.editor).not.toBeNull();
    await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 200});
    scroll.reconcile(frame());
    const after = frame();
    expect(scroll.snapshot()).toMatchObject({scrollLeft: 2025, scrollTop: 4812});
    const panes = after.frame.renderTransaction.cellPanes;
    expect(panes).toHaveLength(mode === "ordinary" ? 1 : 4);
    const leading = Object.fromEntries(panes.map(pane => [pane.id,
      hitTestWorkbookGridCell(after, {x: pane.viewportRect.left + 0.01, y: pane.viewportRect.top + 0.01})]));
    expect(leading).toEqual(mode === "ordinary" ? {body: {row: 100, col: 10}} : mode === "frozen" ? {
      corner: {row: 0, col: 0}, "frozen-rows": {row: 0, col: 12}, "frozen-columns": {row: 102, col: 0}, body: {row: 102, col: 12},
    } : {"split:top-left": {row: 100, col: 10}, "split:top-right": {row: 100, col: 20},
      "split:bottom-left": {row: 150, col: 10}, "split:bottom-right": {row: 150, col: 20}});
    if (mode === "split") expect(after.frame.renderTransaction.splitPane!.panes.map(pane => pane.scroll)).toEqual([
      {scrollLeft: 2025, scrollTop: 4812}, {scrollLeft: 4025, scrollTop: 4812},
      {scrollLeft: 2025, scrollTop: 7212}, {scrollLeft: 4025, scrollTop: 7212}]);
    const pane = panes.find(pane => pane.id === "body" || pane.splitPaneId === "top-left") ?? panes[0];
    expect(hitTestWorkbookGridCell(after, {x: pane.viewportRect.left + 0.01, y: pane.viewportRect.top + 0.01}))
      .toEqual({row: mode === "frozen" ? 102 : 100, col: mode === "frozen" ? 12 : 10});
    expect(session.snapshot().editing).toEqual(editing);
    expect(session.snapshot().editing?.input).toBe("ongoing draft");
    expect(after.editor).toMatchObject({id: before.editor!.id});
    expect(after.editor!.anchorRect.top).toBeGreaterThanOrEqual(pane.sheetViewport.top);
    expect(after.editor!.anchorRect.top + after.editor!.anchorRect.height).toBeLessThanOrEqual(pane.sheetViewport.top + pane.sheetViewport.height);
    expect(after.editor!.anchorRect.left).toBeGreaterThanOrEqual(pane.sheetViewport.left);
    expect(after.editor!.anchorRect.left + after.editor!.anchorRect.width).toBeLessThanOrEqual(pane.sheetViewport.left + pane.sheetViewport.width);
    await session.commitEdit();
    expect(session.snapshot().workbook.cell("sheet-1", {row: mode === "frozen" ? 105 : 103, col: mode === "frozen" ? 13 : 11})?.input).toBe("ongoing draft");
  } finally {session.dispose();}
});
