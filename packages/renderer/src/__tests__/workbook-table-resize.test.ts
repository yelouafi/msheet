import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {createWorkbookTableResize, hitTestWorkbookTableResize} from "../workbook-table-resize";
const viewport = {width: 600, height: 300, scrollLeft: 0, scrollTop: 0};
async function setup() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  return {session, frame: createWorkbookGridFrame(session.snapshot(), viewport), drag: createWorkbookTableResize(() => {})};
}
it("hits the painted table corner, previews both axes without mutation, and emits one command", async () => {
  const {session, frame, drag} = await setup(), before = session.snapshot();
  expect(hitTestWorkbookTableResize(frame, {x: 250, y: 96})).toBe(true);
  expect(drag.begin(frame, 1, {x: 250, y: 96})).toBe(true);
  expect(drag.move(frame, 2, {x: 350, y: 144})).toBe(false);
  expect(drag.move(frame, 1, {x: 350, y: 144})).toBe(true);
  expect(drag.snapshot()?.bounds.bottomRight).toEqual({row: 4, col: 2});
  expect(session.snapshot()).toBe(before);
  const preview = createWorkbookGridFrame(before, viewport, {}, drag.snapshot());
  expect(preview.frame.overlayCommandGroups[4].length).toBeGreaterThan(0);
  const captured = drag.snapshot();
  expect(drag.end(preview, 2, {x: 450, y: 168})).toBeNull();
  drag.cancelPointer(2);
  expect(drag.snapshot()).toBe(captured);
  const command = drag.end(preview, 1, {x: 450, y: 168});
  expect(command).toMatchObject({kind: "session.resizeTable", end: {row: 5, col: 3}});
  expect(drag.snapshot()).toBeNull();
  expect((await session.execute(command!)).status).toBe("committed"); session.dispose();
});
it("cancels stale drags and keeps cancellation and unchanged release mutation-free", async () => {
  const {session, frame, drag} = await setup();
  drag.begin(frame, 1, {x: 250, y: 96});
  expect(drag.end(frame, 1, {x: 250, y: 96})).toBeNull();
  drag.begin(frame, 1, {x: 250, y: 96});
  expect(drag.end(frame, 1, {x: NaN, y: 96})).toBeNull();
  expect(drag.snapshot()).toBeNull();
  drag.begin(frame, 1, {x: 250, y: 96}); drag.cancelPointer(2); expect(drag.snapshot()).not.toBeNull();
  drag.cancelPointer(1); expect(drag.snapshot()).toBeNull();
  drag.begin(frame, 1, {x: 250, y: 96});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "changed"}]});
  expect(drag.end(createWorkbookGridFrame(session.snapshot(), viewport), 1, {x: 350, y: 144})).toBeNull();
  expect(drag.snapshot()).toBeNull(); session.dispose();
});
it("uses frozen/scroll geometry and clamps a drag to the semantic minimum", async () => {
  const {session, drag} = await setup();
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 1});
  const frame = createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 50, scrollTop: 24});
  expect(drag.begin(frame, 1, {x: 200, y: 72})).toBe(true);
  drag.move(frame, 1, {x: -100, y: -100});
  expect(drag.snapshot()?.bounds.bottomRight).toEqual({row: 0, col: 0});
  drag.cancel(); session.dispose();
});

it("advances a stationary edge drag with scrolling without changing selection or workbook", async () => {
  const {createWorkbookGridViewport} = await import("../workbook-grid-viewport");
  const {session, frame, drag} = await setup(), before = session.snapshot();
  const scroll = createWorkbookGridViewport(viewport, () => {}); scroll.reconcile(frame);
  drag.begin(frame, 1, {x: 250, y: 96});
  const point = {x: 620, y: 320};
  drag.move(frame, 1, point);
  const first = drag.snapshot()!.bounds.bottomRight;
  for (let index = 0; index < 5; index++) {
    expect(scroll.dragTableResize(point, 50)).toBe(true);
    drag.move(frame, 1, point, scroll.snapshot());
  }
  expect(scroll.snapshot().scrollLeft).toBeGreaterThan(0);
  expect(scroll.snapshot().scrollTop).toBeGreaterThan(0);
  expect(drag.snapshot()!.bounds.bottomRight.row).toBeGreaterThan(first.row);
  expect(drag.snapshot()!.bounds.bottomRight.col).toBeGreaterThan(first.col);
  expect(session.snapshot()).toBe(before);
  for (let index = 0; index < 30; index++) {scroll.dragTableResize(point, 50); drag.move(frame, 1, point, scroll.snapshot());}
  const command = drag.end(frame, 1, point, scroll.snapshot());
  expect(command?.end).toEqual({row: 19, col: 9});
  session.dispose();
});
