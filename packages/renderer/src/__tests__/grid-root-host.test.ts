import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { describe, expect, it } from "vitest";
import {
  createGridInteractionLayerHostModel,
  createGridRootElementHostModel,
  createGridRootHostModel,
} from "../grid-root-host";
import { buildGridRenderTransaction } from "../transaction";

function createLayout() {
  return buildGridLayoutMetrics({
    cols: 5,
    defaultColumnWidth: 100,
    defaultRowHeight: 24,
    rows: 5,
  });
}

describe("grid root host models", () => {
  it("creates the root element host model", () => {
    expect(createGridRootElementHostModel()).toEqual({
      className:
        "min-w-0 flex-1 overflow-hidden outline-none relative select-none",
      tabIndex: 0,
      testId: "grid-root",
    });
  });

  it("groups root and interaction layer hosts into one root host model", () => {
    const layout = createLayout();
    const renderTransaction = createFrozenRenderTransaction(layout);

    expect(createGridRootHostModel({
      layout,
      renderTransaction,
      surfaceCursor: "crosshair",
    })).toEqual({
      root: {
        className:
          "min-w-0 flex-1 overflow-hidden outline-none relative select-none",
        tabIndex: 0,
        testId: "grid-root",
      },
      interactionLayer: {
        className: "absolute z-[2] select-none",
        style: {
          cursor: "crosshair",
          height: "168px",
          left: "50px",
          top: "24px",
          touchAction: "none",
          width: "600px",
        },
        testId: "grid-interaction-layer",
      },
    });
  });

  it("creates the interaction layer host model from layout and transaction", () => {
    const layout = createLayout();
    const renderTransaction = createFrozenRenderTransaction(layout);

    expect(createGridInteractionLayerHostModel({
      layout,
      renderTransaction,
      surfaceCursor: "crosshair",
    })).toEqual({
      className: "absolute z-[2] select-none",
      style: {
        cursor: "crosshair",
        height: "168px",
        left: "50px",
        top: "24px",
        touchAction: "none",
        width: "600px",
      },
      testId: "grid-interaction-layer",
    });
  });
});

function createFrozenRenderTransaction(layout: ReturnType<typeof createLayout>) {
  return buildGridRenderTransaction({
    chrome: {
      columnHeaderHeight: 24,
      rowHeaderWidth: 50,
    },
    freeze: {
      frozenColumns: 1,
      frozenRows: 2,
    },
    layout,
    viewport: {
      height: 180,
      scrollLeft: 0,
      scrollTop: 0,
      width: 320,
    },
  });
}
