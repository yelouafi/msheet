import { describe, expect, it } from "vitest";
import type { SelectionState } from "@msheet/core/types";
import type { GridInteractionBodyOverlayHit } from "../grid-interaction-hit-testing";
import type { GridHeaderHit } from "../header-hit-testing";
import {
  isGridSurfaceTableSelectionEvent,
  resolveGridSurfaceBodyContextMenuTarget,
  resolveGridSurfaceBodyOverlayCursor,
  resolveGridSurfaceBodyOverlayPointerDownIntent,
  resolveGridSurfaceHeaderContextMenuIntent,
  resolveGridSurfaceHeaderCursor,
  resolveGridSurfaceHeaderDoubleClickIntent,
  resolveGridSurfaceHeaderMouseDownIntent,
  resolveGridSurfaceTableSelectionCursor,
  resolveGridSurfaceTableSelectionPointerDownIntent,
} from "../grid-surface-interaction-intents";
import type { GridSurfaceInteractionResolver } from "../grid-surface-interaction-resolver";
import type { TableSelectionHit } from "../table-selection-hit-testing";

const singleCellSelection: SelectionState = {
  activeCell: { row: 0, col: 0 },
  ranges: [{
    start: { row: 0, col: 0 },
    end: { row: 0, col: 0 },
  }],
};

describe("grid surface interaction intents", () => {
  it("resolves body overlay cursor and drag intents from surface hits", () => {
    const hit: GridInteractionBodyOverlayHit = {
      cursor: "crosshair",
      fillHandleRect: { height: 6, left: 10, top: 10, width: 6 },
      frame: {
        rect: { height: 24, left: 0, top: 0, width: 100 },
        sides: {
          bottom: null,
          left: null,
          right: null,
          top: null,
        },
      },
      kind: "fill-handle",
    };
    const resolver = createResolver({
      getBodyOverlayHit: () => hit,
    });

    expect(resolveGridSurfaceBodyOverlayCursor({
      clientX: 10,
      clientY: 10,
      interactionResolver: resolver,
    })).toBe("crosshair");
    expect(resolveGridSurfaceBodyOverlayPointerDownIntent({
      clientX: 10,
      clientY: 10,
      interactionResolver: resolver,
    })).toEqual({ kind: "fill-drag" });
  });

  it("resolves table selection cursors and pointer intents", () => {
    const dataHit: TableSelectionHit = {
      bounds: createBounds(1, 1, 3, 1),
      includeHeaders: false,
      kind: "column",
      tableId: "table-1",
    };
    const fullHit: TableSelectionHit = {
      bounds: createBounds(0, 1, 3, 1),
      includeHeaders: true,
      kind: "column",
      tableId: "table-1",
    };
    const resolver = createResolver({
      getTableSelectionHit: (_clientX, _clientY, clickCount) =>
        clickCount >= 2 ? fullHit : dataHit,
    });

    expect(isGridSurfaceTableSelectionEvent({
      clientX: 10,
      clientY: 10,
      formulaMode: false,
      interactionResolver: resolver,
    })).toBe(true);
    expect(isGridSurfaceTableSelectionEvent({
      clientX: 10,
      clientY: 10,
      formulaMode: true,
      interactionResolver: resolver,
    })).toBe(false);
    expect(resolveGridSurfaceTableSelectionCursor({
      clientX: 10,
      clientY: 10,
      formulaMode: false,
      interactionResolver: resolver,
    })).toContain("svg");
    expect(resolveGridSurfaceTableSelectionPointerDownIntent({
      clientX: 10,
      clientY: 10,
      detail: 2,
      formulaMode: false,
      interactionResolver: resolver,
      selection: singleCellSelection,
    })?.hit).toBe(fullHit);
  });

  it("resolves header cursor and pointer intents", () => {
    const hit: GridHeaderHit = {
      col: 2,
      kind: "column",
      resizeCol: 2,
      resizeWidth: 120,
    };
    const resolver = createResolver({
      getHeaderHit: () => hit,
    });

    expect(resolveGridSurfaceHeaderCursor({
      clientX: 10,
      clientY: 10,
      interactionResolver: resolver,
    })).toBe("col-resize");
    expect(resolveGridSurfaceHeaderMouseDownIntent({
      additive: false,
      clientX: 10,
      clientY: 10,
      interactionResolver: resolver,
      shift: false,
    })).toEqual({
      col: 2,
      kind: "resize-column",
      startWidth: 120,
    });
    expect(resolveGridSurfaceHeaderDoubleClickIntent({
      clientX: 10,
      clientY: 10,
      interactionResolver: resolver,
    })).toEqual({
      col: 2,
      kind: "autofit-column",
    });
    expect(resolveGridSurfaceHeaderContextMenuIntent({
      clientX: 10,
      clientY: 10,
      interactionResolver: resolver,
    })).toEqual({
      col: 2,
      kind: "column",
    });
  });

  it("resolves body context menu target from surface cell hits", () => {
    const selection: SelectionState = {
      activeCell: { row: 1, col: 2 },
      ranges: [{
        start: { row: 1, col: 0 },
        end: { row: 1, col: 4 },
      }],
    };

    expect(resolveGridSurfaceBodyContextMenuTarget({
      clientX: 10,
      clientY: 10,
      cols: 5,
      getCellFromPoint: () => ({ row: 1, col: 2 }),
      rows: 5,
      selection,
    })).toEqual({
      coord: { row: 1, col: 2 },
      kind: "row",
      selected: true,
    });
  });
});

function createResolver(
  overrides: Partial<GridSurfaceInteractionResolver>,
): GridSurfaceInteractionResolver {
  return {
    getBodyOverlayHit: () => null,
    getCellFromPoint: () => null,
    getColumnHeaderFromPoint: () => null,
    getHeaderHit: () => null,
    getRowHeaderFromPoint: () => null,
    getSheetPointFromPoint: () => null,
    getTableSelectionHit: () => null,
    ...overrides,
  };
}

function createBounds(top: number, left: number, bottom: number, right: number) {
  return {
    topLeft: { row: top, col: left },
    bottomRight: { row: bottom, col: right },
  };
}
