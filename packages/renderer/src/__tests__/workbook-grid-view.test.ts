import {createWorkbookPrintSettingsCommand} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {expect, it} from "vitest";
import {createWorkbookGridView} from "../workbook-grid-view";
import {createWorkbookGridWindowInput} from "../workbook-grid-window";
import {createWorkbookSession} from "@msheet/session/runtime";
it("bounds zoom and publishes stable view options while isolating observers", () => {
  const errors: unknown[] = [], view = createWorkbookGridView({}, error => errors.push(error));
  const before = view.snapshot(); let calls = 0;
  view.subscribe(() => {throw new Error("observer");}); view.subscribe(() => {calls++;});
  view.setZoom(100); expect(view.snapshot()).toBe(before);
  view.stepZoom(1); expect(view.snapshot()).toMatchObject({zoomPercent: 110, options: {zoom: 1.1}});
  view.setZoom(1000); expect(view.snapshot()).toMatchObject({zoomPercent: 200, canZoomIn: false});
  view.stepZoom(1); expect(calls).toBe(2);
  view.setZoom(-10); expect(view.snapshot()).toMatchObject({zoomPercent: 50, canZoomOut: false});
  view.setShowHeadings(false); view.setShowFormulas(true);
  expect(view.snapshot().options).toEqual({zoom: 0.5, showHeadings: false, showFormulas: true});
  expect(before.options).toEqual({zoom: 1, showHeadings: true, showFormulas: false});
  expect(errors).toHaveLength(calls);
  view.setZoom(NaN); expect(view.snapshot().zoomPercent).toBe(100);
});
it("scales default headers with zoom and hides headers and outline gutters together", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    await session.execute({kind: "outline.create", sheetId: "sheet-1", axis: "row", start: 2, end: 4, collapsed: false});
    const captured = session.snapshot();
    const visible = createWorkbookGridWindowInput(captured, {zoom: 2});
    expect(visible.chrome.columnHeaderHeight).toBe(48);
    expect(visible.chrome.rowHeaderWidth - (visible.chrome.rowOutlineGutterWidth ?? 0)).toBe(100);
    expect(visible.chrome.rowOutlineGutterWidth).toBeGreaterThan(0);
    const hidden = createWorkbookGridWindowInput(captured, {zoom: 2, showHeadings: false});
    expect(hidden.chrome).toEqual({rowHeaderWidth: 0, columnHeaderHeight: 0, rowOutlineGutterWidth: 0, columnOutlineGutterHeight: 0});
    expect(hidden.layout).toBe(visible.layout);
    const custom = createWorkbookGridWindowInput(captured, {zoom: 2, chrome: {rowHeaderWidth: 17, columnHeaderHeight: 19}}).chrome;
    expect(custom.rowHeaderWidth - (custom.rowOutlineGutterWidth ?? 0)).toBe(17);
    expect(custom.columnHeaderHeight).toBe(19);
    expect(session.snapshot()).toBe(captured);
  } finally {session.dispose();}
});

it("stores bounded split preferences per sheet and clears them when freezing", async () => {
  const session = createWorkbookSession({}, () => {});
  const view = createWorkbookGridView({splitPreferences: {"sheet-1": {verticalRatio: 100}, gone: {horizontalRatio: 0.5}}});
  view.reconcile(session.snapshot());
  const before = view.snapshot();
  expect(before.splitPreference).toEqual({horizontalRatio: null, verticalRatio: 0.95});
  expect(before.splitPreferences.gone).toBeUndefined();
  await session.createSheet("Other"); view.reconcile(session.snapshot());
  expect(view.snapshot().splitPreference).toEqual({horizontalRatio: null, verticalRatio: null});
  view.setSplitRatio(session.snapshot().activeSheetId, "horizontal", 0.4);
  session.activateSheet("sheet-1"); view.reconcile(session.snapshot());
  expect(view.snapshot().splitPreference).toEqual(before.splitPreference);
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 0}); view.reconcile(session.snapshot());
  expect(view.snapshot().splitPreference.verticalRatio).toBeNull();
  expect(before.splitPreference.verticalRatio).toBe(0.95);
  session.dispose();
});

it("drags, cancels, removes and keyboard-adjusts split dividers without changing selection", () => {
  const session = createWorkbookSession({}, () => {}), view = createWorkbookGridView();
  view.reconcile(session.snapshot()); view.setSplitRatio("sheet-1", "vertical", 0.5);
  const frame = () => createWorkbookGridFrame(session.snapshot(), {width: 800, height: 600, scrollLeft: 0, scrollTop: 0}, view.snapshot().options);
  const bar = frame().frame.renderTransaction.splitPane!.bars[0], selection = session.snapshot().selection;
  const point = {x: bar.rect.left + 3, y: 100};
  expect(view.beginSplitDrag(frame(), 1, point)).toBe(true);
  expect(view.moveSplitDrag(frame(), 2, {x: 650, y: 100})).toBe(false);
  expect(view.moveSplitDrag(frame(), 1, {x: 650, y: 100})).toBe(true);
  expect(view.snapshot().splitPreference.verticalRatio).toBe(0.8);
  view.cancelSplitDrag(1); expect(view.snapshot().splitPreference.verticalRatio).toBe(0.5);
  view.beginSplitDrag(frame(), 3, point); view.moveSplitDrag(frame(), 3, {x: 55, y: 100});
  expect(view.snapshot().splitPreference.verticalRatio).toBeNull();
  view.cancelSplitDrag(3); view.stepSplitDivider(frame(), "vertical", 1);
  expect(view.snapshot().splitPreference.verticalRatio).toBeGreaterThan(0.5);
  expect(session.snapshot().selection).toBe(selection);
  session.dispose();
});

it("derives and caches page views from print settings across navigation and zoom", async () => {
  const session = createWorkbookSession({rows: 100, cols: 20}, () => {}), view = createWorkbookGridView();
  await session.execute(createWorkbookPrintSettingsCommand(session.snapshot(), {kind: "setActiveSheetPrintSettings", settings: {
    printArea: [{start: {row: 0, col: 0}, end: {row: 60, col: 10}}], manualRowBreaks: [20],
  }}));
  const frame = () => createWorkbookGridFrame(session.snapshot(), {width: 800, height: 600, scrollLeft: 0, scrollTop: 0}, view.snapshot().options);
  expect(frame().frame.pageLayout.pageCount).toBe(0);
  view.setWorksheetViewMode("page-break-preview");
  const page = frame().frame.pageLayout;
  expect(page.pageCount).toBeGreaterThan(1);
  expect(page.breaks).toEqual(expect.arrayContaining([expect.objectContaining({axis: "row", index: 20, kind: "manual"})]));
  await session.selectCell("sheet-1", {row: 2, col: 2});
  expect(frame().frame.pageLayout).toBe(page);
  view.setZoom(200);
  const zoomed = frame().frame.pageLayout;
  expect(zoomed.pageCount).toBe(page.pageCount);
  expect(zoomed.pages[0].rect.width).toBe(page.pages[0].rect.width * 2);
  view.setWorksheetViewMode("page-layout"); expect(frame().frame.pageLayout.mode).toBe("page-layout");
  view.setWorksheetViewMode("normal"); expect(frame().frame.pageLayout.pages).toHaveLength(0);
  session.dispose();
});
