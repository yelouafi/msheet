import { describe, expect, it } from "vitest";
import { createGridSurfacePointerDownDispatcher } from "../grid-surface-pointer-dispatcher";

describe("grid surface pointer dispatcher", () => {
  it("gives body overlays first chance to consume pointer down", () => {
    const calls: string[] = [];
    const dispatch = createGridSurfacePointerDownDispatcher({
      onBodyOverlayPointerDown: () => {
        calls.push("body-overlay");
        return true;
      },
      onCellPointerDown: () => {
        calls.push("cell");
      },
      onTableSelectionPointerDown: () => {
        calls.push("table-selection");
        return true;
      },
    });

    dispatch({});

    expect(calls).toEqual(["body-overlay"]);
  });

  it("gives table selection second chance before cell pointer drag", () => {
    const calls: string[] = [];
    const dispatch = createGridSurfacePointerDownDispatcher({
      onBodyOverlayPointerDown: () => {
        calls.push("body-overlay");
        return false;
      },
      onCellPointerDown: () => {
        calls.push("cell");
      },
      onTableSelectionPointerDown: () => {
        calls.push("table-selection");
        return true;
      },
    });

    dispatch({});

    expect(calls).toEqual(["body-overlay", "table-selection"]);
  });

  it("falls back to cell pointer drag when higher-priority surfaces do not consume", () => {
    const calls: string[] = [];
    const dispatch = createGridSurfacePointerDownDispatcher({
      onBodyOverlayPointerDown: () => {
        calls.push("body-overlay");
        return false;
      },
      onCellPointerDown: () => {
        calls.push("cell");
      },
      onTableSelectionPointerDown: () => {
        calls.push("table-selection");
        return false;
      },
    });

    dispatch({});

    expect(calls).toEqual(["body-overlay", "table-selection", "cell"]);
  });
});
