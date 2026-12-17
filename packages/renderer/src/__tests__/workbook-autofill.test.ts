import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {createWorkbookAutofill, hitTestWorkbookAutofill} from "../workbook-autofill";
const viewport = {width: 600, height: 300, scrollLeft: 0, scrollTop: 0};
async function setup() {
  const session = createWorkbookSession({rows: 40, cols: 10}, () => {});
  await session.pasteText("1\n3");
  return {session, frame: createWorkbookGridFrame(session.snapshot(), viewport), drag: createWorkbookAutofill(() => {})};
}
it("hits the painted handle and previews without mutations before committing the series", async () => {
  const {session, frame, drag} = await setup(), before = session.snapshot();
  expect(hitTestWorkbookAutofill(frame, {x: 150, y: 72})).toBe(true);
  expect(drag.begin(frame, 1, {x: 150, y: 72})).toBe(true);
  expect(drag.begin(frame, 2, {x: 150, y: 72})).toBe(false);
  expect(drag.move(frame, 2, {x: 100, y: 130})).toBe(false);
  expect(drag.move(frame, 1, {x: 100, y: 130})).toBe(true);
  expect(drag.snapshot()?.bounds.bottomRight).toEqual({row: 4, col: 0});
  expect(session.snapshot()).toBe(before);
  const previewFrame = createWorkbookGridFrame(before, viewport, {}, null, drag.snapshot());
  expect(previewFrame.frame.overlayCommandGroups).not.toEqual(frame.frame.overlayCommandGroups);
  const preview = drag.snapshot();
  expect(drag.end(previewFrame, 2, {x: 100, y: 154})).toBeNull();
  drag.cancelPointer(2); expect(drag.snapshot()).toBe(preview);
  expect(drag.move(previewFrame, 1, {x: NaN, y: 154})).toBe(false);
  expect(drag.snapshot()).toBe(preview);
  const command = drag.end(previewFrame, 1, {x: 100, y: 154});
  expect(command?.target).toEqual({row: 5, col: 0}); expect(drag.snapshot()).toBeNull();
  expect((await session.execute(command!)).status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 5, col: 0})?.input).toBe("11"); session.dispose();
});
it("cancels stale selections, revisions, invalid releases and matching pointers", async () => {
  const {session, frame, drag} = await setup();
  drag.begin(frame, 1, {x: 150, y: 72}); drag.cancelPointer(2); expect(drag.snapshot()).not.toBeNull();
  drag.cancelPointer(1); expect(drag.snapshot()).toBeNull();
  drag.begin(frame, 1, {x: 150, y: 72}); expect(drag.end(frame, 1, {x: NaN, y: 130})).toBeNull();
  drag.begin(frame, 1, {x: 150, y: 72});
  session.navigate("right"); drag.reconcile(createWorkbookGridFrame(session.snapshot(), viewport)); expect(drag.snapshot()).toBeNull();
  const fresh = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(hitTestWorkbookAutofill(fresh, {x: NaN, y: 48})).toBe(false);
  session.dispose();
});
it("maps frozen and scrolled coordinates and advances stationary edge drags", async () => {
  const {session, drag} = await setup();
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 1});
  const frame = createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 50, scrollTop: 12});
  expect(drag.begin(frame, 1, {x: 150, y: 60})).toBe(true);
  drag.move(frame, 1, {x: 100, y: 130}); expect(drag.snapshot()?.command?.target).toEqual({row: 4, col: 0});
  drag.move(frame, 1, {x: 100, y: 130}, {scrollLeft: 50, scrollTop: 108});
  expect(drag.snapshot()?.command?.target).toEqual({row: 8, col: 0});
  drag.move(frame, 1, {x: -100, y: -100}); expect(drag.snapshot()?.command).toBeNull();
  drag.cancel(); session.dispose();
});
it("rejects revision and zoom changes and hides the handle for an editing source", async () => {
  const {session, frame, drag} = await setup();
  drag.begin(frame, 1, {x: 150, y: 72});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 0, input: "changed"}]});
  expect(drag.end(createWorkbookGridFrame(session.snapshot(), viewport), 1, {x: 100, y: 130})).toBeNull();
  const fresh = createWorkbookGridFrame(session.snapshot(), viewport);
  drag.begin(fresh, 1, {x: 150, y: 72});
  await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 200});
  drag.reconcile(createWorkbookGridFrame(session.snapshot(), viewport)); expect(drag.snapshot()).toBeNull();
  session.beginEdit();
  const editing = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(drag.begin(editing, 1, {x: 150, y: 72})).toBe(false); expect(drag.snapshot()).toBeNull();
  expect(editing.autofill).toBeNull(); expect(hitTestWorkbookAutofill(editing, {x: 150, y: 72})).toBe(false);
  session.dispose();
});

it("does not commit a release inside the source even after a valid extension preview", async () => {
  const {session, frame, drag} = await setup(), before = session.snapshot();
  expect(drag.begin(frame, 1, {x: 150, y: 72})).toBe(true);
  drag.move(frame, 1, {x: 100, y: 130}); expect(drag.snapshot()?.command).not.toBeNull();
  expect(drag.end(frame, 1, {x: 100, y: 60})).toBeNull();
  expect(drag.snapshot()).toBeNull(); expect(session.snapshot()).toBe(before);
  expect(drag.move(frame, 1, {x: 100, y: 130})).toBe(false);
  session.dispose();
});
