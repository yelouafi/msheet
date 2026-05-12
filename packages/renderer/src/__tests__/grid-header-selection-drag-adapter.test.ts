import { describe, expect, it, vi } from "vitest";
import {
  createGridHeaderSelectionDragAdapter,
  getGridHeaderSelectionDragTarget,
} from "../grid-header-selection-drag-adapter";
import type { GridSurfaceInteractionResolver } from "../grid-surface-interaction-resolver";

function createResolver({
  col = null,
  row = null,
}: {
  col?: number | null;
  row?: number | null;
} = {}): GridSurfaceInteractionResolver {
  return {
    getBodyOverlayHit: vi.fn(() => null),
    getCellFromPoint: vi.fn(() => null),
    getColumnHeaderFromPoint: vi.fn(() => col),
    getHeaderHit: vi.fn(() => null),
    getRowHeaderFromPoint: vi.fn(() => row),
    getSheetPointFromPoint: vi.fn(() => null),
    getTableSelectionHit: vi.fn(() => null),
  };
}

describe("grid header selection drag adapter", () => {
  it("updates column header drags from window mouse moves", () => {
    const onIntent = vi.fn();
    const adapter = createGridHeaderSelectionDragAdapter({
      getInteractionResolver: () => createResolver({ col: 3 }),
      onIntent,
    });

    adapter.start("column");
    adapter.onWindowMouseMove({
      buttons: 1,
      clientX: 240,
      clientY: 8,
    });

    expect(onIntent).toHaveBeenCalledWith({
      col: 3,
      kind: "extend-column-header-selection",
    });
  });

  it("updates row header drags and clears on mouseup", () => {
    const onIntent = vi.fn();
    const adapter = createGridHeaderSelectionDragAdapter({
      getInteractionResolver: () => createResolver({ row: 4 }),
      onIntent,
    });

    adapter.start("row");
    adapter.onWindowMouseMove({
      buttons: 1,
      clientX: 8,
      clientY: 120,
    });
    adapter.onWindowMouseUp();
    adapter.onWindowMouseMove({
      buttons: 1,
      clientX: 8,
      clientY: 144,
    });

    expect(onIntent).toHaveBeenCalledTimes(1);
    expect(onIntent).toHaveBeenCalledWith({
      kind: "extend-row-header-selection",
      row: 4,
    });
  });

  it("clears the active drag when the primary mouse button is no longer down", () => {
    const onIntent = vi.fn();
    const adapter = createGridHeaderSelectionDragAdapter({
      getInteractionResolver: () => createResolver({ col: 2 }),
      onIntent,
    });

    adapter.start("column");
    adapter.onWindowMouseMove({
      buttons: 0,
      clientX: 180,
      clientY: 8,
    });
    adapter.onWindowMouseMove({
      buttons: 1,
      clientX: 240,
      clientY: 8,
    });

    expect(onIntent).not.toHaveBeenCalled();
  });

  it("resolves drag targets by active axis", () => {
    const columnResolver = createResolver({ col: 7, row: 9 });
    const rowResolver = createResolver({ col: 7, row: 9 });

    expect(getGridHeaderSelectionDragTarget({
      axis: "column",
      clientX: 300,
      clientY: 20,
      interactionResolver: columnResolver,
    })).toEqual({ axis: "column", col: 7 });
    expect(getGridHeaderSelectionDragTarget({
      axis: "row",
      clientX: 300,
      clientY: 20,
      interactionResolver: rowResolver,
    })).toEqual({ axis: "row", row: 9 });
    expect(columnResolver.getColumnHeaderFromPoint).toHaveBeenCalledWith(300, true);
    expect(rowResolver.getRowHeaderFromPoint).toHaveBeenCalledWith(20, true);
  });
});
