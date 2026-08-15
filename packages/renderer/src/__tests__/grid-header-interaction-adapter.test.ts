import { describe, expect, it, vi } from "vitest";
import {
  createGridHeaderInteractionAdapter,
  type GridHeaderInteractionActions,
  type GridHeaderInteractionMouseEvent,
} from "../grid-header-interaction-adapter";
import type { GridSurfaceInteractionResolver } from "../grid-surface-interaction-resolver";
import type { GridHeaderHit } from "../header-hit-testing";

function createResolver(hit: GridHeaderHit | null): GridSurfaceInteractionResolver {
  return {
    getBodyOverlayHit: vi.fn(() => null),
    getCellFromPoint: vi.fn(() => null),
    getColumnHeaderFromPoint: vi.fn(() => null),
    getHeaderHit: vi.fn(() => hit),
    getRowHeaderFromPoint: vi.fn(() => null),
    getSheetPointFromPoint: vi.fn(() => null),
    getTableSelectionHit: vi.fn(() => null),
  };
}

function createMouseEvent(overrides: Partial<GridHeaderInteractionMouseEvent> = {}): GridHeaderInteractionMouseEvent {
  return {
    button: 0,
    clientX: 10,
    clientY: 20,
    ctrlKey: false,
    metaKey: false,
    shiftKey: false,
    preventDefault: vi.fn(),
    stopPropagation: vi.fn(),
    ...overrides,
  };
}

function createActions(calls: unknown[]): GridHeaderInteractionActions {
  return {
    autofitColumn: (action) => calls.push({ action: "autofit-column", ...action }),
    autofitRow: (action) => calls.push({ action: "autofit-row", ...action }),
    openColumnContextMenu: (action) => calls.push({ action: "open-column-context-menu", ...action }),
    openRowContextMenu: (action) => calls.push({ action: "open-row-context-menu", ...action }),
    resizeColumn: (action) => calls.push({ action: "resize-column", ...action }),
    resizeRow: (action) => calls.push({ action: "resize-row", ...action }),
    selectAll: () => calls.push({ action: "select-all" }),
    selectColumn: (action) => {
      calls.push({ action: "select-column", ...action });
    },
    selectRow: (action) => {
      calls.push({ action: "select-row", ...action });
    },
    setCursor: (cursor) => calls.push({ action: "set-cursor", cursor }),
  };
}

describe("grid header interaction adapter", () => {
  it("routes mouse down header intents to header actions", () => {
    const calls: unknown[] = [];
    const event = createMouseEvent({
      clientX: 30,
      clientY: 5,
      ctrlKey: true,
      shiftKey: true,
    });
    const adapter = createGridHeaderInteractionAdapter({
      actions: createActions(calls),
      getInteractionResolver: () => createResolver({
        col: 2,
        kind: "column",
        resizeCol: null,
        resizeWidth: 0,
      }),
    });

    adapter.onMouseDown(event);

    expect(event.preventDefault).toHaveBeenCalledTimes(1);
    expect(event.stopPropagation).toHaveBeenCalledTimes(1);
    expect(calls).toEqual([
      {
        action: "select-column",
        additive: true,
        col: 2,
        shift: true,
      },
    ]);
  });

  it("routes resize, autofit, context menu, and cursor events", () => {
    const calls: unknown[] = [];
    const actions = createActions(calls);

    createGridHeaderInteractionAdapter({
      actions,
      getInteractionResolver: () => createResolver({
        kind: "row",
        resizeHeight: 24,
        resizeRow: 4,
        row: 4,
      }),
    }).onMouseDown(createMouseEvent({ clientY: 48 }));

    createGridHeaderInteractionAdapter({
      actions,
      getInteractionResolver: () => createResolver({
        col: 3,
        kind: "column",
        resizeCol: 3,
        resizeWidth: 96,
      }),
    }).onDoubleClick(createMouseEvent({ clientX: 96 }));

    createGridHeaderInteractionAdapter({
      actions,
      getInteractionResolver: () => createResolver({
        kind: "row",
        resizeHeight: 24,
        resizeRow: null,
        row: 6,
      }),
    }).onContextMenu(createMouseEvent({ clientX: 8, clientY: 144 }));

    const hoverAdapter = createGridHeaderInteractionAdapter({
      actions,
      getInteractionResolver: () => createResolver({
        col: 7,
        kind: "column",
        resizeCol: 7,
        resizeWidth: 120,
      }),
    });
    hoverAdapter.onMouseMove(createMouseEvent({ clientX: 120 }));
    hoverAdapter.onMouseLeave();

    expect(calls).toEqual([
      {
        action: "resize-row",
        row: 4,
        startClientY: 48,
        startHeight: 24,
      },
      {
        action: "autofit-column",
        col: 3,
      },
      {
        action: "open-row-context-menu",
        clientX: 8,
        clientY: 144,
        row: 6,
      },
      {
        action: "set-cursor",
        cursor: "col-resize",
      },
      {
        action: "set-cursor",
        cursor: null,
      },
    ]);
  });

  it("ignores non-primary mouse down and empty header hits", () => {
    const calls: unknown[] = [];
    const secondaryEvent = createMouseEvent({ button: 2 });
    const emptyHitEvent = createMouseEvent();

    createGridHeaderInteractionAdapter({
      actions: createActions(calls),
      getInteractionResolver: () => createResolver({
        kind: "corner",
      }),
    }).onMouseDown(secondaryEvent);
    createGridHeaderInteractionAdapter({
      actions: createActions(calls),
      getInteractionResolver: () => createResolver(null),
    }).onMouseDown(emptyHitEvent);

    expect(calls).toEqual([]);
    expect(secondaryEvent.preventDefault).not.toHaveBeenCalled();
    expect(emptyHitEvent.preventDefault).not.toHaveBeenCalled();
  });
});
