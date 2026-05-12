import { describe, expect, it } from "vitest";
import {
  createGridSurfaceController,
} from "../grid-surface-controller";

describe("grid surface controller", () => {
  it("composes surface pointer, hover, body, and cursor handlers", () => {
    const calls: string[] = [];
    const controller = createGridSurfaceController({
      body: {
        onContextMenu: () => {
          calls.push("context-menu");
        },
        onDoubleClick: () => {
          calls.push("double-click");
        },
      },
      bodyOverlay: {
        cursor: "crosshair",
        onPointerDown: () => {
          calls.push("body-overlay-down");
          return false;
        },
        onPointerLeave: () => {
          calls.push("body-overlay-leave");
        },
        onPointerMove: () => {
          calls.push("body-overlay-move");
        },
      },
      cell: {
        onPointerDown: () => {
          calls.push("cell-down");
        },
        onWindowBlur: () => {
          calls.push("window-blur");
        },
        onWindowPointerCancel: () => {
          calls.push("window-pointer-cancel");
        },
        onWindowPointerMove: () => {
          calls.push("window-pointer-move");
        },
        onWindowPointerUp: () => {
          calls.push("window-pointer-up");
        },
      },
      tableSelection: {
        cursor: "cell",
        onPointerDown: () => {
          calls.push("table-selection-down");
          return false;
        },
        onPointerLeave: () => {
          calls.push("table-selection-leave");
        },
        onPointerMove: () => {
          calls.push("table-selection-move");
        },
      },
    });

    controller.onPointerDown({});
    controller.onPointerMove({});
    controller.onPointerLeave();
    controller.onContextMenu({});
    controller.onDoubleClick({});
    controller.onWindowPointerMove({});
    controller.onWindowPointerUp({});
    controller.onWindowPointerCancel({});
    controller.onWindowBlur();

    expect(controller.surfaceCursor).toBe("crosshair");
    expect(calls).toEqual([
      "body-overlay-down",
      "table-selection-down",
      "cell-down",
      "body-overlay-move",
      "table-selection-move",
      "body-overlay-leave",
      "table-selection-leave",
      "context-menu",
      "double-click",
      "window-pointer-move",
      "window-pointer-up",
      "window-pointer-cancel",
      "window-blur",
    ]);
  });

  it("keeps body overlay pointer handling ahead of table and cell handlers", () => {
    const calls: string[] = [];
    const controller = createGridSurfaceController({
      body: {
        onContextMenu: () => {},
        onDoubleClick: () => {},
      },
      bodyOverlay: {
        cursor: null,
        onPointerDown: () => {
          calls.push("body-overlay-down");
          return true;
        },
        onPointerLeave: () => {},
        onPointerMove: () => {},
      },
      cell: {
        onPointerDown: () => {
          calls.push("cell-down");
        },
        onWindowBlur: () => {},
        onWindowPointerCancel: () => {},
        onWindowPointerMove: () => {},
        onWindowPointerUp: () => {},
      },
      tableSelection: {
        cursor: "cell",
        onPointerDown: () => {
          calls.push("table-selection-down");
          return true;
        },
        onPointerLeave: () => {},
        onPointerMove: () => {},
      },
    });

    controller.onPointerDown({});

    expect(controller.surfaceCursor).toBe("cell");
    expect(calls).toEqual(["body-overlay-down"]);
  });
});
