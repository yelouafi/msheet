import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {createWorkbookGridViewport} from "../workbook-grid-viewport";
import {getWorkbookSelectionDragStep} from "../workbook-selection-drag";
const viewport = {width: 600, height: 300, scrollLeft: 0, scrollTop: 0};

it("scrolls and hits the destination from one bounded step without changing the workbook", () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), before = session.snapshot();
  const frame = createWorkbookGridFrame(before, viewport), scroll = createWorkbookGridViewport(viewport, () => {});
  scroll.reconcile(frame);
  const next = scroll.dragSelection({x: 650, y: 350}, "both", 50)!;
  expect(next.scrolling).toBe(true);
  expect(next.scroll.scrollLeft).toBeGreaterThan(0); expect(next.scroll.scrollTop).toBeGreaterThan(0);
  expect(next.cell!.row).toBeGreaterThan(10); expect(next.cell!.col).toBeGreaterThan(4);
  expect(scroll.snapshot().scrollTop).toBe(next.scroll.scrollTop);
  expect(session.snapshot()).toBe(before);
  expect(getWorkbookSelectionDragStep(frame, viewport, {x: 650, y: 350}, "both", 5000)?.scroll).toEqual(next.scroll);
  session.dispose();
});

it("preserves the other axis for header drags and respects frozen cells", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 1});
  const current = {...viewport, scrollLeft: 200, scrollTop: 240}, frame = createWorkbookGridFrame(session.snapshot(), current);
  const row = getWorkbookSelectionDragStep(frame, current, {x: 20, y: 350}, "row", 50)!;
  expect(row.scroll.scrollLeft).toBe(200); expect(row.scroll.scrollTop).toBeGreaterThan(240);
  expect(row.cell!.col).toBe(0); expect(row.cell!.row).toBeGreaterThan(20);
  const column = getWorkbookSelectionDragStep(frame, current, {x: 650, y: 10}, "column", 50)!;
  expect(column.scroll.scrollTop).toBe(240); expect(column.scroll.scrollLeft).toBeGreaterThan(200);
  expect(column.cell!.row).toBe(0);
  const frozen = getWorkbookSelectionDragStep(frame, current, {x: 75, y: 35}, "both", 50)!;
  expect(frozen.cell).toEqual({row: 0, col: 0}); expect(frozen.scroll).toEqual({scrollLeft: 200, scrollTop: 240});
  session.dispose();
});

it("stops at worksheet limits and ignores invalid clock and pointer input", () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  const frame = createWorkbookGridFrame(session.snapshot(), viewport), scroll = createWorkbookGridViewport(viewport, () => {});
  scroll.reconcile(frame);
  expect(scroll.dragSelection({x: -100, y: -100}, "both", 50)).toMatchObject({scrolling: false, cell: {row: 0, col: 0}});
  for (let count = 0; count < 100; count++) scroll.dragSelection({x: 1000, y: 1000}, "both", 50);
  expect(scroll.dragSelection({x: 1000, y: 1000}, "both", 50)?.scrolling).toBe(false);
  expect(scroll.snapshot().scrollLeft).toBe(frame.scrollbarModel.horizontal!.maxScroll);
  expect(scroll.snapshot().scrollTop).toBe(frame.scrollbarModel.vertical!.maxScroll);
  const before = scroll.snapshot();
  expect(scroll.dragSelection({x: NaN, y: 500}, "both", 50)).toBeNull();
  expect(scroll.dragSelection({x: 500, y: 500}, "both", -1)).toBeNull();
  expect(scroll.snapshot()).toBe(before); session.dispose();
});
