import {expect, it} from "vitest";
import {WorkbookObjectPointerController} from "../workbook-object-pointer";
it("owns one pointer, rejects invalid movement, and finishes or cancels exactly once", () => {
  const controller = new WorkbookObjectPointerController();
  expect(controller.begin({objectId: "chart", handle: "nw", pointerId: 4, x: 10, y: 20})).toBe(true);
  expect(controller.begin({objectId: "other", handle: null, pointerId: 5, x: 0, y: 0})).toBe(false);
  expect(controller.move({pointerId: 5, x: 99, y: 99})).toBeNull();
  expect(controller.move({pointerId: 4, x: NaN, y: 0})).toBeNull();
  expect(controller.finish({pointerId: 4, x: 25, y: 5})).toEqual({objectId: "chart", handle: "nw", mode: "resize", deltaX: 15, deltaY: -15});
  expect(controller.finish({pointerId: 4, x: 25, y: 5})).toBeNull();
  controller.begin({objectId: "chart", handle: null, pointerId: 4, x: 10, y: 20});
  expect(controller.cancel(5)).toBe(false); expect(controller.cancel(4)).toBe(true);
  expect(controller.move({pointerId: 4, x: 20, y: 30})).toBeNull();
});
