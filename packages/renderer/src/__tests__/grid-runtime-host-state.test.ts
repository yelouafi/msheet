import { describe, expect, it } from "vitest";
import type { GridCanvasSurface } from "../canvas";
import { createGridRuntimeHostState } from "../grid-runtime-host-state";

describe("grid runtime host state", () => {
  it("tracks attached hosts and snapshots them with runtime status", () => {
    const state = createGridRuntimeHostState<
      { kind: "root" },
      TestCanvasSurface,
      { kind: "overlay" }
    >();
    const rootElement = { kind: "root" } as const;
    const canvasElement = createTestCanvasSurface();
    const overlayHostElement = { kind: "overlay" } as const;

    expect(state.attachRootElement(rootElement)).toBe(true);
    expect(state.attachRootElement(rootElement)).toBe(false);
    state.attachCanvasElement(canvasElement);
    state.attachOverlayHostElement(overlayHostElement);

    expect(state.getRootElement()).toBe(rootElement);
    expect(state.getCanvasElement()).toBe(canvasElement);
    expect(state.getOverlayHostElement()).toBe(overlayHostElement);
    expect(state.getSnapshot(null, "mounted")).toEqual({
      canvasElement,
      overlayHostElement,
      rendererModel: null,
      rootElement,
      status: "mounted",
    });

    state.clear();

    expect(state.getSnapshot(null, "disposed")).toEqual({
      canvasElement: null,
      overlayHostElement: null,
      rendererModel: null,
      rootElement: null,
      status: "disposed",
    });
  });
});

interface TestCanvasSurface extends GridCanvasSurface {
  kind: "canvas";
}

function createTestCanvasSurface(): TestCanvasSurface {
  return {
    height: 0,
    kind: "canvas",
    width: 0,
    getContext: () => null,
  };
}
