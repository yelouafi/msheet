import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {resolveWorkbookImageDrag} from "../workbook-image-drag";
it("converts zoomed drag deltas into durable anchors and enforces minimum resize dimensions", async () => {
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {});
  await session.execute({kind: "image.create", definition: {sheetId: "sheet-1", name: "Image", zIndex: 1,
    anchor: {cell: {row: 1, col: 1}, offsetX: 0, offsetY: 0, width: 300, height: 200}, image: {contentType: "image/png", data: "AQ=="}}});
  await session.execute({kind: "sheet.setZoom", sheetId: "sheet-1", zoom: 200});
  const frame = createWorkbookGridFrame(session.snapshot(), {width: 1500, height: 1000, scrollLeft: 0, scrollTop: 0});
  const moved = resolveWorkbookImageDrag(frame, "object-1", {mode: "move", handle: null, deltaX: 100, deltaY: 48})!;
  expect(moved.rect.left).toBe(frame.images.objects[0].rect.left + 100);
  expect(moved.command.anchor.width).toBe(300); expect(moved.command.anchor.height).toBe(200);
  expect((await session.execute(moved.command)).status).toBe("committed");
  const after = createWorkbookGridFrame(session.snapshot(), {width: 1500, height: 1000, scrollLeft: 0, scrollTop: 0});
  expect(after.images.objects[0].rect).toEqual(moved.rect);
  expect(await session.execute(moved.command)).toMatchObject({status: "rejected", code: "staleRevision"});
  const resized = resolveWorkbookImageDrag(after, "object-1", {mode: "resize", handle: "se", deltaX: -2000, deltaY: -2000})!;
  expect(resized.command.anchor.width).toBe(24); expect(resized.command.anchor.height).toBe(24);
  expect(resized.handles.find(handle => handle.handle === "se")?.rect.left).toBe(40);
  expect(resolveWorkbookImageDrag(after, "object-1", {mode: "move", handle: null, deltaX: NaN, deltaY: 0})).toBeNull();
  session.dispose();
});

it("culls images, shares object stacking, preserves old frames and disables protected gestures", async () => {
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  const session = createWorkbookSession({rows: 100, cols: 30}, () => {}), sheetId = "sheet-1";
  const anchor = {cell: {row: 1, col: 3}, offsetX: 5, offsetY: 7, width: 300, height: 200};
  await session.execute({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 1, anchor, chart: {type: "column"}}});
  await session.execute({kind: "image.create", definition: {sheetId, name: "Image", zIndex: 1, anchor, image: {contentType: "image/png", data: "AQ=="}}});
  const viewport = {width: 800, height: 450, scrollLeft: 0, scrollTop: 0};
  const first = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(first.images.objects[0].rect).toEqual({left: 305, top: 31, width: 300, height: 200});
  expect(first.images.objects[0].zIndex).toBeGreaterThan(first.charts.objects[0].zIndex);
  expect(createWorkbookGridFrame(session.snapshot(), {...viewport, scrollTop: 1000}).images.objects).toHaveLength(0);
  await session.execute({kind: "sheet.setFreeze", sheetId, rows: 2, cols: 4});
  expect(createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 90, scrollTop: 80}).images.objects[0].rect).toEqual(first.images.objects[0].rect);
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, editObjects: false}}});
  const protectedFrame = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(protectedFrame.images.objects[0].deleteCommand).toBeNull();
  expect(resolveWorkbookImageDrag(protectedFrame, "object-2", {mode: "move", handle: null, deltaX: 100, deltaY: 0})).toBeNull();
  expect(first.images.objects[0].deleteCommand).not.toBeNull();
  expect(await session.execute({kind: "session.setImageAnchor", objectId: "object-2", sheetId, expectedRevision: session.snapshot().workbook.revision, anchor: {...anchor, width: 400}})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  session.dispose();
});
