import {expect, it} from "vitest";
import {WorkbookObjectPointerController} from "../workbook-object-pointer";

it("reports a body drag (no handle) as a move with signed deltas on every move and on finish", () => {
  const controller = new WorkbookObjectPointerController();
  expect(controller.begin({objectId: "img", handle: null, pointerId: 1, x: 100, y: 50})).toBe(true);
  expect(controller.move({pointerId: 1, x: 90, y: 80})).toEqual({objectId: "img", mode: "move", handle: null, deltaX: -10, deltaY: 30});
  expect(controller.finish({pointerId: 1, x: 130, y: 40})).toEqual({objectId: "img", mode: "move", handle: null, deltaX: 30, deltaY: -10});
});

it("reports each handle drag as a resize carrying its handle", () => {
  const controller = new WorkbookObjectPointerController();
  controller.begin({objectId: "img", handle: "se", pointerId: 2, x: 0, y: 0});
  expect(controller.move({pointerId: 2, x: 5, y: 6})).toEqual({objectId: "img", mode: "resize", handle: "se", deltaX: 5, deltaY: 6});
});

it("refuses to begin a gesture from any non-finite start coordinate or pointer id", () => {
  const controller = new WorkbookObjectPointerController();
  expect(controller.begin({objectId: "img", handle: null, pointerId: 1, x: NaN, y: 0})).toBe(false);
  expect(controller.begin({objectId: "img", handle: null, pointerId: 1, x: 0, y: Infinity})).toBe(false);
  expect(controller.begin({objectId: "img", handle: null, pointerId: NaN, x: 0, y: 0})).toBe(false);
  expect(controller.move({pointerId: 1, x: 5, y: 5})).toBeNull();
  expect(controller.begin({objectId: "img", handle: null, pointerId: 1, x: 0, y: 0})).toBe(true);
});

it("keeps ownership when another pointer tries to finish, and cancels without an id", () => {
  const controller = new WorkbookObjectPointerController();
  controller.begin({objectId: "img", handle: null, pointerId: 1, x: 0, y: 0});
  expect(controller.finish({pointerId: 2, x: 9, y: 9})).toBeNull();
  expect(controller.move({pointerId: 1, x: 3, y: 4})).toMatchObject({deltaX: 3, deltaY: 4});
  expect(controller.cancel()).toBe(true);
  expect(controller.move({pointerId: 1, x: 3, y: 4})).toBeNull();
  expect(controller.cancel()).toBe(false);
});
