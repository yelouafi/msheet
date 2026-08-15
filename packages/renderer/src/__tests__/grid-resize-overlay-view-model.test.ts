import { describe, expect, it } from "vitest";
import { createGridResizeOverlayViewModel } from "../grid-resize-overlay-view-model";

describe("grid resize overlay view model", () => {
  it("creates a stable column resize preview contract", () => {
    const preview = {
      axis: "column" as const,
      currentClientPos: 240,
      size: 128,
    };

    expect(createGridResizeOverlayViewModel({
      preview,
      rootRect: {
        height: 360,
        left: 50,
        top: 20,
        width: 640,
      },
    })).toEqual({
      axis: "column",
      badgePosition: {
        left: 248,
        top: 28,
      },
      cursor: "col-resize",
      guideRect: {
        height: 360,
        left: 240,
        top: 20,
        transform: "translateX(-1px)",
        width: 2,
      },
      id: "resize-preview:column",
      kind: "resize-preview",
      label: "128px",
      preview,
    });
  });

  it("creates a stable row resize preview contract", () => {
    const preview = {
      axis: "row" as const,
      currentClientPos: 180,
      size: 44,
    };

    expect(createGridResizeOverlayViewModel({
      preview,
      rootRect: {
        height: 360,
        left: 50,
        top: 20,
        width: 640,
      },
    })).toEqual({
      axis: "row",
      badgePosition: {
        left: 58,
        top: 188,
      },
      cursor: "row-resize",
      guideRect: {
        height: 2,
        left: 50,
        top: 180,
        transform: "translateY(-1px)",
        width: 640,
      },
      id: "resize-preview:row",
      kind: "resize-preview",
      label: "44px",
      preview,
    });
  });

  it("does not create a resize overlay without preview and root placement", () => {
    expect(createGridResizeOverlayViewModel({
      preview: null,
      rootRect: {
        height: 360,
        left: 50,
        top: 20,
        width: 640,
      },
    })).toBeNull();
    expect(createGridResizeOverlayViewModel({
      preview: {
        axis: "column",
        currentClientPos: 240,
        size: 128,
      },
      rootRect: null,
    })).toBeNull();
  });
});
