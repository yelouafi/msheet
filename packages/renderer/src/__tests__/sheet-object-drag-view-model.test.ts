import { describe, expect, it } from "vitest";
import {
  resolveGridSheetObjectDragPreviewRect,
  resolveGridSheetObjectResizeRect,
} from "../sheet-object-drag-view-model";

const rect = {
  height: 80,
  left: 100,
  top: 50,
  width: 120,
};

describe("sheet object drag view model", () => {
  it("derives move previews without changing the object size", () => {
    expect(resolveGridSheetObjectDragPreviewRect(rect, {
      deltaX: 20,
      deltaY: -10,
      handle: null,
      mode: "move",
    })).toEqual({
      height: 80,
      left: 120,
      top: 40,
      width: 120,
    });
  });

  it("resizes from the requested edge and preserves the opposite edge", () => {
    expect(resolveGridSheetObjectResizeRect(rect, 30, 20, "nw")).toEqual({
      height: 60,
      left: 130,
      top: 70,
      width: 90,
    });
  });

  it("enforces the minimum size while resizing from either side", () => {
    expect(resolveGridSheetObjectResizeRect(rect, 200, 200, "nw")).toEqual({
      height: 24,
      left: 196,
      top: 106,
      width: 24,
    });
    expect(resolveGridSheetObjectResizeRect(rect, -200, -200, "se")).toEqual({
      height: 24,
      left: 100,
      top: 50,
      width: 24,
    });
  });
});
