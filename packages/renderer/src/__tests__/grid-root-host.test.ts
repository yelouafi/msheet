import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { describe, expect, it } from "vitest";
import {
  createGridRootElementHostModel,
  createGridRootHostModel,
  createGridScrollSizerElementHostModel,
  createGridSurfaceElementHostModel,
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
        "min-w-0 flex-1 overflow-auto outline-none relative select-none",
      tabIndex: 0,
      testId: "grid-root",
    });
  });

  it("groups root, scroll sizer, and surface hosts into one root host model", () => {
    const layout = createLayout();
    const renderTransaction = createFrozenRenderTransaction(layout);

    expect(createGridRootHostModel({
      layout,
      renderTransaction,
      surfaceCursor: "crosshair",
    })).toEqual({
      root: {
        className:
          "min-w-0 flex-1 overflow-auto outline-none relative select-none",
        tabIndex: 0,
        testId: "grid-root",
      },
      scrollSizer: {
        ariaHidden: true,
        className: "pointer-events-none",
        style: {
          height: "192px",
          width: "650px",
        },
        testId: "grid-scroll-sizer",
      },
      surface: {
        className: "absolute z-[2] select-none",
        style: {
          cursor: "crosshair",
          height: "168px",
          left: "50px",
          top: "24px",
          touchAction: "none",
          width: "600px",
        },
        testId: "grid-surface",
      },
    });
  });

  it("creates the surface element host model from layout and transaction", () => {
    const layout = createLayout();
    const renderTransaction = createFrozenRenderTransaction(layout);

    expect(createGridSurfaceElementHostModel({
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
      testId: "grid-surface",
    });
  });

  it("creates the scroll sizer host model from layout and transaction", () => {
    const layout = createLayout();
    const renderTransaction = createFrozenRenderTransaction(layout);

    expect(createGridScrollSizerElementHostModel({
      layout,
      renderTransaction,
    })).toEqual({
      ariaHidden: true,
      className: "pointer-events-none",
      style: {
        height: "192px",
        width: "650px",
      },
      testId: "grid-scroll-sizer",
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
