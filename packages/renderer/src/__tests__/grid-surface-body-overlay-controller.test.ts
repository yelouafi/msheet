import { describe, expect, it, vi } from "vitest";
import {
  createGridSurfaceBodyOverlayController,
  type GridSurfaceBodyOverlayPointerEvent,
} from "../grid-surface-body-overlay-controller";
import type { GridInteractionBodyOverlayHit } from "../grid-interaction-hit-testing";
import type { GridSurfaceInteractionResolver } from "../grid-surface-interaction-resolver";

function createResolver(hit: GridInteractionBodyOverlayHit | null): GridSurfaceInteractionResolver {
  return {
    getBodyOverlayHit: vi.fn(() => hit),
    getCellFromPoint: vi.fn(() => null),
    getColumnHeaderFromPoint: vi.fn(() => null),
    getHeaderHit: vi.fn(() => null),
    getRowHeaderFromPoint: vi.fn(() => null),
    getSheetPointFromPoint: vi.fn(() => null),
    getTableSelectionHit: vi.fn(() => null),
  };
}

function createPointerEvent(
  overrides: Partial<GridSurfaceBodyOverlayPointerEvent> = {},
): GridSurfaceBodyOverlayPointerEvent {
  return {
    button: 0,
    buttons: 0,
    clientX: 10,
    clientY: 20,
    isPrimary: true,
    pointerId: 7,
    pointerType: "mouse",
    preventDefault: vi.fn(),
    stopPropagation: vi.fn(),
    ...overrides,
  };
}

const fillHandleHit: GridInteractionBodyOverlayHit = {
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

const table = {
  columns: [],
  hasHeaders: true,
  id: "table-1",
  name: "Table1",
  range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
  sheetId: "sheet-1",
};

const tableResizeHit: GridInteractionBodyOverlayHit = {
  cursor: "nwse-resize",
  handleBounds: {
    rect: { height: 8, left: 10, top: 10, width: 8 },
  },
  kind: "table-resize",
  table,
};

describe("grid surface body overlay controller", () => {
  it("updates and clears the body overlay cursor", () => {
    const setCursor = vi.fn();
    const controller = createGridSurfaceBodyOverlayController({
      actions: {
        setCursor,
        startFillDrag: vi.fn(),
        startTableResizeDrag: vi.fn(),
      },
      getInteractionResolver: () => createResolver(fillHandleHit),
    });

    controller.onPointerMove(createPointerEvent({ buttons: 0 }));
    controller.onPointerMove(createPointerEvent({ buttons: 1 }));
    controller.onPointerLeave();

    expect(setCursor).toHaveBeenCalledTimes(2);
    expect(setCursor).toHaveBeenNthCalledWith(1, "crosshair");
    expect(setCursor).toHaveBeenNthCalledWith(2, null);
  });

  it("starts fill drag from a primary fill-handle pointer down", () => {
    const startFillDrag = vi.fn(() => true);
    const event = createPointerEvent();
    const controller = createGridSurfaceBodyOverlayController({
      actions: {
        setCursor: vi.fn(),
        startFillDrag,
        startTableResizeDrag: vi.fn(),
      },
      getInteractionResolver: () => createResolver(fillHandleHit),
    });

    expect(controller.onPointerDown(event)).toBe(true);
    expect(event.preventDefault).toHaveBeenCalledTimes(1);
    expect(event.stopPropagation).toHaveBeenCalledTimes(1);
    expect(startFillDrag).toHaveBeenCalledWith(7);
  });

  it("starts table resize drag from a primary table-resize pointer down", () => {
    const startTableResizeDrag = vi.fn(() => true);
    const event = createPointerEvent();
    const controller = createGridSurfaceBodyOverlayController({
      actions: {
        setCursor: vi.fn(),
        startFillDrag: vi.fn(),
        startTableResizeDrag,
      },
      getInteractionResolver: () => createResolver(tableResizeHit),
    });

    expect(controller.onPointerDown(event)).toBe(true);
    expect(startTableResizeDrag).toHaveBeenCalledWith(table, 7);
  });

  it("ignores non-primary, secondary mouse, and empty overlay pointer downs", () => {
    const startFillDrag = vi.fn(() => true);
    const actions = {
      setCursor: vi.fn(),
      startFillDrag,
      startTableResizeDrag: vi.fn(() => true),
    };

    expect(createGridSurfaceBodyOverlayController({
      actions,
      getInteractionResolver: () => createResolver(fillHandleHit),
    }).onPointerDown(createPointerEvent({ isPrimary: false }))).toBe(false);
    expect(createGridSurfaceBodyOverlayController({
      actions,
      getInteractionResolver: () => createResolver(fillHandleHit),
    }).onPointerDown(createPointerEvent({ button: 2 }))).toBe(false);
    expect(createGridSurfaceBodyOverlayController({
      actions,
      getInteractionResolver: () => createResolver(null),
    }).onPointerDown(createPointerEvent())).toBe(false);

    expect(startFillDrag).not.toHaveBeenCalled();
  });
});
