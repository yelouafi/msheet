import { describe, expect, it } from "vitest";
import { createGridSurfacePointerHoverDispatcher } from "../grid-surface-pointer-hover-dispatcher";

describe("grid surface pointer hover dispatcher", () => {
  it("dispatches pointer move to body overlay before table selection hover", () => {
    const calls: string[] = [];
    const dispatcher = createGridSurfacePointerHoverDispatcher({
      onBodyOverlayPointerLeave: () => {
        calls.push("body-overlay-leave");
      },
      onBodyOverlayPointerMove: () => {
        calls.push("body-overlay-move");
      },
      onTableSelectionPointerLeave: () => {
        calls.push("table-selection-leave");
      },
      onTableSelectionPointerMove: () => {
        calls.push("table-selection-move");
      },
    });

    dispatcher.onPointerMove({});

    expect(calls).toEqual(["body-overlay-move", "table-selection-move"]);
  });

  it("clears body overlay and table selection hover state on leave", () => {
    const calls: string[] = [];
    const dispatcher = createGridSurfacePointerHoverDispatcher({
      onBodyOverlayPointerLeave: () => {
        calls.push("body-overlay-leave");
      },
      onBodyOverlayPointerMove: () => {
        calls.push("body-overlay-move");
      },
      onTableSelectionPointerLeave: () => {
        calls.push("table-selection-leave");
      },
      onTableSelectionPointerMove: () => {
        calls.push("table-selection-move");
      },
    });

    dispatcher.onPointerLeave();

    expect(calls).toEqual(["body-overlay-leave", "table-selection-leave"]);
  });
});
