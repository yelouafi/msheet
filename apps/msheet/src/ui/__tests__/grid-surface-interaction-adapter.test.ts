import { describe, expect, it } from "vitest";
import {
  createGridSurfaceInteractionAdapter,
} from "../grid-surface-interaction-adapter";
import type { GridSurfaceInteractionInput } from "../grid-surface-interaction-input";

const interaction = {} as GridSurfaceInteractionInput;

describe("grid surface interaction adapter", () => {
  it("assembles body, hover, pointer, and cursor handlers", () => {
    const calls: string[] = [];
    const adapter = createGridSurfaceInteractionAdapter({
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
      },
      interaction,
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

    adapter.onPointerDown({});
    adapter.onPointerMove({});
    adapter.onPointerLeave();
    adapter.onContextMenu({});
    adapter.onDoubleClick({});

    expect(adapter.surfaceCursor).toBe("crosshair");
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
    ]);
  });

  it("stops pointer down dispatch after a higher-priority handler consumes it", () => {
    const calls: string[] = [];
    const adapter = createGridSurfaceInteractionAdapter({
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
      },
      interaction,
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

    adapter.onPointerDown({});

    expect(adapter.surfaceCursor).toBe("cell");
    expect(calls).toEqual(["body-overlay-down"]);
  });
});
