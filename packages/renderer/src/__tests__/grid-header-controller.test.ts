import { describe, expect, it, vi } from "vitest";
import {
  createGridHeaderController,
} from "../grid-header-controller";
import type {
  GridHeaderInteractionActions,
  GridHeaderInteractionMouseEvent,
} from "../grid-header-interaction-adapter";
import type { GridSurfaceInteractionResolver } from "../grid-surface-interaction-resolver";
import type { GridHeaderHit } from "../header-hit-testing";

function createResolver({
  col = null,
  hit = null,
  row = null,
}: {
  col?: number | null;
  hit?: GridHeaderHit | null;
  row?: number | null;
} = {}): GridSurfaceInteractionResolver {
  return {
    getBodyOverlayHit: vi.fn(() => null),
    getCellFromPoint: vi.fn(() => null),
    getColumnHeaderFromPoint: vi.fn(() => col),
    getHeaderHit: vi.fn(() => hit),
    getRowHeaderFromPoint: vi.fn(() => row),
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

function createActions(calls: unknown[], selectResult: boolean | void = true): GridHeaderInteractionActions {
  return {
    autofitColumn: (action) => {
      calls.push({ action: "autofit-column", ...action });
    },
    autofitRow: (action) => {
      calls.push({ action: "autofit-row", ...action });
    },
    openColumnContextMenu: (action) => {
      calls.push({ action: "open-column-context-menu", ...action });
    },
    openRowContextMenu: (action) => {
      calls.push({ action: "open-row-context-menu", ...action });
    },
    resizeColumn: (action) => {
      calls.push({ action: "resize-column", ...action });
    },
    resizeRow: (action) => {
      calls.push({ action: "resize-row", ...action });
    },
    selectAll: () => {
      calls.push({ action: "select-all" });
    },
    selectColumn: (action) => {
      calls.push({ action: "select-column", ...action });
      return selectResult;
    },
    selectRow: (action) => {
      calls.push({ action: "select-row", ...action });
      return selectResult;
    },
    setCursor: (cursor) => {
      calls.push({ action: "set-cursor", cursor });
    },
  };
}

describe("grid header controller", () => {
  it("starts header selection drag after a successful column selection action", () => {
    const calls: unknown[] = [];
    const dragIntents: unknown[] = [];
    let resolver = createResolver({
      hit: {
        col: 1,
        kind: "column",
        resizeCol: null,
        resizeWidth: 0,
      },
    });
    const controller = createGridHeaderController<GridHeaderInteractionMouseEvent>({
      getActions: () => createActions(calls, true),
      getInteractionResolver: () => resolver,
      onSelectionDragIntent: (intent) => {
        dragIntents.push(intent);
      },
    });

    controller.onMouseDown(createMouseEvent({
      clientX: 80,
      clientY: 8,
      shiftKey: true,
    }));
    resolver = createResolver({ col: 3 });
    controller.onWindowMouseMove({
      buttons: 1,
      clientX: 260,
      clientY: 8,
    });

    expect(calls).toEqual([
      {
        action: "select-column",
        additive: false,
        col: 1,
        shift: true,
      },
    ]);
    expect(dragIntents).toEqual([
      {
        col: 3,
        kind: "extend-column-header-selection",
      },
    ]);
  });

  it("does not start header selection drag when the selection action returns false", () => {
    const calls: unknown[] = [];
    const dragIntents: unknown[] = [];
    let resolver = createResolver({
      hit: {
        kind: "row",
        resizeHeight: 24,
        resizeRow: null,
        row: 2,
      },
    });
    const controller = createGridHeaderController<GridHeaderInteractionMouseEvent>({
      getActions: () => createActions(calls, false),
      getInteractionResolver: () => resolver,
      onSelectionDragIntent: (intent) => {
        dragIntents.push(intent);
      },
    });

    controller.onMouseDown(createMouseEvent({ clientY: 60 }));
    resolver = createResolver({ row: 4 });
    controller.onWindowMouseMove({
      buttons: 1,
      clientX: 8,
      clientY: 120,
    });

    expect(calls).toEqual([
      {
        action: "select-row",
        additive: false,
        row: 2,
        shift: false,
      },
    ]);
    expect(dragIntents).toEqual([]);
  });

  it("clears active selection drag before resize actions", () => {
    const calls: unknown[] = [];
    const dragIntents: unknown[] = [];
    let resolver = createResolver({
      hit: {
        col: 1,
        kind: "column",
        resizeCol: null,
        resizeWidth: 0,
      },
    });
    const controller = createGridHeaderController<GridHeaderInteractionMouseEvent>({
      getActions: () => createActions(calls, true),
      getInteractionResolver: () => resolver,
      onSelectionDragIntent: (intent) => {
        dragIntents.push(intent);
      },
    });

    controller.onMouseDown(createMouseEvent());
    resolver = createResolver({
      hit: {
        col: 2,
        kind: "column",
        resizeCol: 2,
        resizeWidth: 96,
      },
    });
    controller.onMouseDown(createMouseEvent({ clientX: 160 }));
    resolver = createResolver({ col: 4 });
    controller.onWindowMouseMove({
      buttons: 1,
      clientX: 300,
      clientY: 8,
    });

    expect(calls).toEqual([
      {
        action: "select-column",
        additive: false,
        col: 1,
        shift: false,
      },
      {
        action: "resize-column",
        col: 2,
        startClientX: 160,
        startWidth: 96,
      },
    ]);
    expect(dragIntents).toEqual([]);
  });
});
