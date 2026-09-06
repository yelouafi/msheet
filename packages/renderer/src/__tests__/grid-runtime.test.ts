import { describe, expect, it, vi } from "vitest";
import type { RectBounds } from "@msheet/core/bounds";
import type {
  CellCoord,
  CellData,
  SelectionState,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createGridRuntime,
  type GridRuntimeSessionBinding,
  type GridRuntimeKeyboardClipboardController,
  type GridRuntimeRootInteractionSystem,
  type GridRuntimeRootInteractionController,
  type GridRuntimeScrollInteractionController,
  type GridRuntimeSurfaceController,
} from "../grid-runtime";
import type { GridCanvasSurface } from "../canvas";
import {
  createGridRendererInput,
  type GridRendererCellSource,
} from "../grid-renderer-input";
import type {
  GridRendererInteractionSession,
  GridRendererInvalidationSource,
  GridRendererSessionWithCells,
} from "../grid-renderer-session";
import {
  type GridRootVirtualScrollController,
} from "../grid-root-virtual-scroll-controller";
import type {
  CanvasCellSourceReadModel,
} from "../sheet-canvas-cell-model";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};
const selection: SelectionState = {
  activeCell: { row: 0, col: 0 },
  ranges: [{
    start: { row: 0, col: 0 },
    end: { row: 0, col: 0 },
  }],
};
const emptyRendererCellSource: GridRendererCellSource<CanvasCellSourceReadModel, null> = {
  cacheScope: {},
  renderKey: "empty",
  reader: {
    createReadContext: () => null,
    getCellReadModel: (row, col) => ({
      bounds: createBounds(row, col, row, col),
      cell: undefined,
      isActive: false,
      isEditing: false,
      isSelected: false,
    }),
    getCellReadModels: () => [],
  },
  resolveDisplayText: () => "",
  resolveTextAlign: () => "left",
  resolveTextClipRect: ({ rect }) => rect,
  resolveTextColorOverride: () => null,
};

describe("grid runtime", () => {
  it("tracks host handles and updates the renderer runtime model", () => {
    const runtime = createGridRuntime<
      { kind: "root" },
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getViewportFallbackSize: () => ({
        height: 500,
        width: 320,
      }),
    });
    const rootElement = { kind: "root" } as const;
    const canvasElement = createTestCanvasSurface();
    const overlayHostElement = { kind: "overlay" } as const;

    runtime.mount({
      canvasElement,
      overlayHostElement,
      rootElement,
    });

    expect(runtime.getSnapshot()).toMatchObject({
      canvasElement,
      overlayHostElement,
      rootElement,
      status: "mounted",
    });

    const rendererModel = runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v1",
    });

    expect(runtime.getRendererModel()).toBe(rendererModel);
    expect(rendererModel.viewportCanvasModel.paintCacheKey).toBe("font-v1");
    expect(runtime.repaint()).toBe(true);
  });

  it("uses the synced window scrollbar model when updating the renderer model", () => {
    const runtime = createGridRuntime<
      { kind: "root" },
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getViewportFallbackSize: () => ({
        height: 160,
        width: 260,
      }),
    });
    const rendererInput = createRendererInput();

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: { kind: "root" },
    });
    const windowState = runtime.syncWindowState({
      chrome,
      cols: 4,
      freeze: rendererInput.renderTransaction.freeze,
      layout: rendererInput.layout,
      rows: 4,
    });

    const rendererModel = runtime.update({
      getGrid: () => null,
      input: rendererInput,
    });

    expect(rendererModel.viewportCanvasModel.scrollbarModel).toBe(
      windowState.model.scrollbarModel,
    );
  });

  it("creates the default point host from the mounted root and renderer viewport", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getViewportFallbackSize: () => ({
        height: 160,
        width: 260,
      }),
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: createTestRootElement({
        height: 160,
        width: 260,
      }),
    });

    const rendererModel = runtime.update({
      input: createRendererInput(),
    });

    expect(rendererModel.surfaceResolverModel.getCellFromPoint(
      chrome.rowHeaderWidth + 12,
      chrome.columnHeaderHeight + 10,
    )).toEqual({ row: 0, col: 0 });
  });

  it("derives the renderer model from session and runtime window state", async () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getViewportFallbackSize: () => ({
        height: 160,
        width: 260,
      }),
    });
    const layout = buildGridLayoutMetrics({
      cols: 4,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 4,
    });
    const session = createTestRendererSession();
    const snapshots: unknown[] = [];
    const unsubscribe = runtime.subscribeRendererModel(() => {
      snapshots.push(runtime.getRendererModel());
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: createTestRootElement({
        height: 160,
        width: 260,
      }),
    });

    bindTestRendererSession(runtime, session);
    const rendererModel = runtime.updateSessionFrame({
      layout,
      paintCacheKey: "font-v1",
    });

    expect(runtime.getRendererModel()).toBe(rendererModel);
    expect(rendererModel.gridWindow.renderTransaction.viewport).toMatchObject({
      height: 160,
      scrollLeft: 0,
      scrollTop: 0,
      width: 260,
    });
    expect(rendererModel.frameModel.layout).toEqual(layout);
    expect(rendererModel.gridWindow.visibleWindow).toBe(
      rendererModel.frameModel.visibleWindow,
    );
    expect(rendererModel.viewportCanvasModel.paintCacheKey).toBe("font-v1");
    await flushRuntimeMicrotasks();
    expect(snapshots).toEqual([rendererModel]);

    const beforeScroll = runtime.getRendererModel();

    expect(runtime.syncActiveCellIntoView({
      activeCell: {
        col: 3,
        row: 3,
      },
    })).toBe(true);
    expect(runtime.getRendererModel()).not.toBe(beforeScroll);
    expect(runtime.getRendererModel()?.gridWindow.renderTransaction.viewport)
      .toMatchObject({
        scrollLeft: 190,
        scrollTop: 0,
      });

    await flushRuntimeMicrotasks();
    expect(snapshots).toEqual([
      rendererModel,
      runtime.getRendererModel(),
    ]);
    unsubscribe();
  });

  it("restores split-pane active lane and scroll positions per worksheet", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getViewportFallbackSize: () => ({
        height: 300,
        width: 500,
      }),
    });
    const rootElement = createTestRootElement({
      height: 300,
      width: 500,
    });
    const layout = buildGridLayoutMetrics({
      cols: 30,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 100,
    });
    let activeSheetId = "sheet-1";
    const session = createTestRendererSession({
      getActiveSheetId: () => activeSheetId,
      gridSize: { cols: 30, rows: 100 },
      sheets: {
        "sheet-1": createTestSheet("sheet-1", "Sheet1"),
        "sheet-2": createTestSheet("sheet-2", "Sheet2"),
      },
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    bindTestRendererSession(runtime, session);
    const sheetOneFrameInput = {
      chrome,
      cols: 30,
      layout,
      rows: 100,
      splitPane: {
        horizontalRatio: null,
        verticalRatio: 0.5,
      },
      splitPaneSheetId: "sheet-1",
    };
    runtime.updateSessionFrame(sheetOneFrameInput);

    rootElement.dispatch("wheel", {
      clientX: 420,
      clientY: 100,
      deltaMode: 0,
      deltaX: 1_000,
      deltaY: 0,
      preventDefault: vi.fn(),
      shiftKey: false,
    });
    const sheetOneModel = runtime.getRendererModel()!.gridWindow.renderTransaction.splitPane!;
    const sheetOneRightScroll = sheetOneModel.panes.find((pane) => pane.id === "right")!
      .scroll.scrollLeft;
    expect(sheetOneModel.activePaneId).toBe("right");
    expect(sheetOneRightScroll).toBeGreaterThan(900);

    activeSheetId = "sheet-2";
    runtime.updateSessionFrame(sheetOneFrameInput);
    const sheetTwoFrameInput = {
      ...sheetOneFrameInput,
      splitPane: {
        horizontalRatio: null,
        verticalRatio: null,
      },
      splitPaneSheetId: "sheet-2",
    };
    const sheetTwoModel = runtime.updateSessionFrame(sheetTwoFrameInput)
      .gridWindow.renderTransaction.splitPane!;
    expect(sheetTwoModel.enabled).toBe(false);

    activeSheetId = "sheet-1";
    runtime.updateSessionFrame(sheetTwoFrameInput);
    const restored = runtime.updateSessionFrame(sheetOneFrameInput)
      .gridWindow.renderTransaction.splitPane!;
    expect(restored.activePaneId).toBe("right");
    expect({
      paneScroll: restored.panes.find((pane) => pane.id === "right")?.scroll.scrollLeft,
      viewportScroll: runtime.getRendererModel()?.gridWindow.renderTransaction.viewport.scrollLeft,
    }).toEqual({
      paneScroll: sheetOneRightScroll,
      viewportScroll: sheetOneRightScroll,
    });
  });

  it("refreshes session-derived renderer models from session invalidation", async () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getViewportFallbackSize: () => ({
        height: 160,
        width: 260,
      }),
    });
    const sheets = {
      "sheet-1": createTestSheet("sheet-1", "Sheet1"),
    };
    const invalidationRef: { current: (() => void) | null } = {
      current: null,
    };
    const detachInvalidation = vi.fn();
    const subscribeRendererInvalidation = vi.fn((listener: () => void) => {
      invalidationRef.current = listener;
      return detachInvalidation;
    });
    const gridSize = { cols: 4, rows: 4 };
    const selectColumnHeader = vi.fn(() => true);
    const session = createTestRendererSession({
      gridSize,
      selectColumnHeader,
      sheets,
    });
    const invalidation: GridRendererInvalidationSource = {
      subscribeRendererInvalidation,
    };
    const rootElement = createTestRootElement({
      height: 160,
      width: 260,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });

    bindTestRendererSession(runtime, session, {
      invalidation,
    });
    const initialModel = runtime.updateSessionFrame({
      paintCacheKey: "font-v1",
    });
    const snapshots: unknown[] = [];
    const unsubscribe = runtime.subscribeRendererModel(() => {
      snapshots.push(runtime.getRendererModel());
    });

    expect(subscribeRendererInvalidation).toHaveBeenCalledTimes(1);
    expect(initialModel.frameModel.layout.width).toBe(400);

    sheets["sheet-1"] = {
      ...sheets["sheet-1"],
      columnWidths: { 0: 150 },
    };
    gridSize.rows = 20;
    const triggerInvalidation = invalidationRef.current;
    if (!triggerInvalidation) {
      throw new Error("expected runtime to subscribe to session invalidation");
    }
    triggerInvalidation();
    await flushRuntimeMicrotasks();

    const refreshedModel = runtime.getRendererModel();
    expect(refreshedModel).not.toBe(initialModel);
    expect(refreshedModel?.frameModel.layout.width).toBe(450);
    expect(refreshedModel?.frameModel.layout.height).toBe(480);
    expect(snapshots).toEqual([refreshedModel]);

    const preventDefault = vi.fn();
    rootElement.dispatch("wheel", {
      deltaMode: 0,
      deltaX: 0,
      deltaY: 1_000,
      preventDefault,
      shiftKey: false,
    });
    expect(preventDefault).toHaveBeenCalled();
    expect(runtime.getRendererModel()?.gridWindow.renderTransaction.viewport.scrollTop)
      .toBeGreaterThan(0);

    rootElement.dispatch("mousedown", createTestHeaderMouseEvent({
      clientX: chrome.rowHeaderWidth + 50,
      clientY: 8,
    }));
    expect(selectColumnHeader).toHaveBeenCalledWith(0, 20, false, false);

    runtime.update({
      input: createRendererInput(),
    });
    expect(detachInvalidation).toHaveBeenCalledTimes(1);
    unsubscribe();
  });

  it("recomputes automatic row heights only when the document changes", async () => {
    const scheduledFrames: (() => void)[] = [];
    const measureCellText = vi.fn(() => ({ height: 44, width: 100 }));
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getResizeMeasurementHost: () => ({ measureCellText }),
      getViewportFallbackSize: () => ({ height: 160, width: 260 }),
      scheduleRepaint: (callback) => {
        let cancelled = false;
        scheduledFrames.push(() => {
          if (!cancelled) callback();
        });
        return () => {
          cancelled = true;
        };
      },
    });
    const invalidationRef: { current: (() => void) | null } = {
      current: null,
    };
    const invalidation: GridRendererInvalidationSource = {
      subscribeRendererInvalidation: (listener) => {
        invalidationRef.current = listener;
        return () => {
          invalidationRef.current = null;
        };
      },
    };
    const sheet = createTestSheet("sheet-1", "Sheet1");
    sheet.cells["0,0"] = {
      input: "wrapped value",
      value: "wrapped value",
      format: { wrapStyle: "wrap" },
    };
    const session = createTestRendererSession({
      cells: {
        "0:0": sheet.cells["0,0"],
      },
      sheets: { "sheet-1": sheet },
    });
    let documentRevision = 1;
    session.grid.getDocumentRevision = () => documentRevision;
    const flushScheduledFrames = () => {
      while (scheduledFrames.length > 0) {
        scheduledFrames.shift()?.();
      }
    };

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: createTestRootElement({ height: 160, width: 260 }),
    });
    bindTestRendererSession(runtime, session, { invalidation });
    runtime.updateSessionFrame();
    flushScheduledFrames();

    expect(measureCellText).toHaveBeenCalledTimes(1);

    invalidationRef.current?.();
    await flushRuntimeMicrotasks();
    flushScheduledFrames();

    expect(measureCellText).toHaveBeenCalledTimes(1);

    documentRevision += 1;
    invalidationRef.current?.();
    await flushRuntimeMicrotasks();
    flushScheduledFrames();

    expect(measureCellText).toHaveBeenCalledTimes(2);
  });

  it("coalesces arrow-key session refreshes to the interaction frame", () => {
    const scheduledRefreshes = new Set<() => void>();
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" },
      TestPointerEvent,
      TestMouseEvent,
      TestWindowPointerEvent,
      TestRootMouseEvent,
      TestWindowMouseEvent,
      TestKeyboardEvent,
      TestClipboardEvent
    >({
      getViewportFallbackSize: () => ({
        height: 160,
        width: 260,
      }),
      scheduleInteractionRefresh: (callback) => {
        scheduledRefreshes.add(callback);
        return () => {
          scheduledRefreshes.delete(callback);
        };
      },
    });
    const sheets = {
      "sheet-1": createTestSheet("sheet-1", "Sheet1"),
    };
    const invalidationRef: { current: (() => void) | null } = {
      current: null,
    };
    const invalidation: GridRendererInvalidationSource = {
      subscribeRendererInvalidation: (listener) => {
        invalidationRef.current = listener;
        return () => {
          invalidationRef.current = null;
        };
      },
    };
    let handledKeyCount = 0;
    const interaction = createTestRendererInteraction({
      handleGridKey: () => {
        handledKeyCount += 1;
        sheets["sheet-1"] = {
          ...sheets["sheet-1"],
          columnWidths: { 0: 100 + handledKeyCount * 10 },
        };
        invalidationRef.current?.();
        return true;
      },
    });
    const rootElement = createTestRootElement({
      height: 160,
      width: 260,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    bindTestRendererSession(runtime, createTestRendererSession({ sheets }), {
      interaction,
      invalidation,
    });
    const initialModel = runtime.updateSessionFrame({
      paintCacheKey: "font-v1",
    });

    rootElement.dispatch("keydown", {
      key: "ArrowDown",
      kind: "keyboard",
    } satisfies TestKeyboardEvent);
    rootElement.dispatch("keydown", {
      key: "ArrowDown",
      kind: "keyboard",
    } satisfies TestKeyboardEvent);

    expect(scheduledRefreshes.size).toBe(1);
    expect(runtime.getRendererModel()).toBe(initialModel);

    const [scheduledRefresh] = scheduledRefreshes;
    scheduledRefreshes.clear();
    scheduledRefresh?.();

    expect(runtime.getRendererModel()).not.toBe(initialModel);
    expect(runtime.getRendererModel()?.frameModel.layout.width).toBe(420);
    expect(scheduledRefreshes.size).toBe(0);

    const beforeNonArrowRefresh = runtime.getRendererModel();
    rootElement.dispatch("keydown", {
      key: "b",
      kind: "keyboard",
    } satisfies TestKeyboardEvent);

    expect(runtime.getRendererModel()).not.toBe(beforeNonArrowRefresh);
    expect(runtime.getRendererModel()?.frameModel.layout.width).toBe(430);
    expect(scheduledRefreshes.size).toBe(0);
  });

  it("detaches old session invalidation when rebinding or disposing", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >();
    const firstDetach = vi.fn();
    const secondDetach = vi.fn();
    const firstInvalidation: GridRendererInvalidationSource = {
      subscribeRendererInvalidation: vi.fn(() => firstDetach),
    };
    const secondInvalidation: GridRendererInvalidationSource = {
      subscribeRendererInvalidation: vi.fn(() => secondDetach),
    };

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: createTestRootElement(),
    });

    bindTestRendererSession(runtime, createTestRendererSession(), {
      invalidation: firstInvalidation,
    });
    expect(firstInvalidation.subscribeRendererInvalidation).toHaveBeenCalledTimes(1);

    bindTestRendererSession(runtime, createTestRendererSession(), {
      invalidation: secondInvalidation,
    });
    expect(firstDetach).toHaveBeenCalledTimes(1);
    expect(secondInvalidation.subscribeRendererInvalidation).toHaveBeenCalledTimes(1);

    runtime.dispose();
    expect(secondDetach).toHaveBeenCalledTimes(1);
  });

  it("publishes sheet overlay model updates", async () => {
    const runtime = createGridRuntime<
      { kind: "root" },
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getViewportFallbackSize: () => ({
        height: 500,
        width: 320,
      }),
    });
    const snapshots: unknown[] = [];
    const unsubscribe = runtime.subscribeSheetOverlayModel(() => {
      snapshots.push(runtime.getSheetOverlayModel());
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: { kind: "root" },
    });

    expect(runtime.getSheetOverlayModel()).toBeNull();

    const rendererModel = runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v1",
    });

    expect(runtime.getSheetOverlayModel()).toBe(
      rendererModel.sheetOverlayModel,
    );
    expect(snapshots).toHaveLength(0);

    await flushRuntimeMicrotasks();

    expect(snapshots).toEqual([rendererModel.sheetOverlayModel]);

    unsubscribe();

    const nextRendererModel = runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v2",
    });
    await flushRuntimeMicrotasks();

    expect(runtime.getSheetOverlayModel()).toBe(
      nextRendererModel.sheetOverlayModel,
    );
    expect(snapshots).toHaveLength(1);
  });

  it("owns context menu state and publishes it through the renderer model", async () => {
    const runtime = createGridRuntime<
      { kind: "root" },
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getViewportFallbackSize: () => ({
        height: 500,
        width: 320,
      }),
    });
    const snapshots: unknown[] = [];

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: { kind: "root" },
    });

    const rendererModel = runtime.update({
      contextMenu: {
        session: {
          gridContextMenu: {
            getModel: (kind: string) => ({
              id: `context-menu:${kind}`,
              kind,
            }),
          },
        },
      },
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v1",
    });
    expect(rendererModel.contextMenu).toBeNull();
    const unsubscribe = runtime.subscribeRendererModel(() => {
      snapshots.push(runtime.getRendererModel()?.contextMenu ?? null);
    });

    expect(runtime.openContextMenu({
      kind: "cell",
      x: 12,
      y: 24,
    })).toBe(true);

    const openModel = runtime.getRendererModel();
    expect(openModel?.contextMenu).toEqual({
      anchorPoint: {
        x: 12,
        y: 24,
      },
      id: "grid-context-menu:cell",
      kind: "grid-context-menu",
      model: {
        id: "context-menu:cell",
        kind: "cell",
      },
      state: {
        kind: "cell",
        x: 12,
        y: 24,
      },
    });
    await flushRuntimeMicrotasks();
    expect(snapshots).toEqual([openModel?.contextMenu]);

    expect(runtime.openContextMenu({
      kind: "cell",
      x: 12,
      y: 24,
    })).toBe(false);
    expect(runtime.closeContextMenu()).toBe(true);
    expect(runtime.getRendererModel()?.contextMenu).toBeNull();
    await flushRuntimeMicrotasks();
    expect(snapshots).toEqual([openModel?.contextMenu, null]);

    unsubscribe();
  });

  it("schedules runtime-owned paints", () => {
    const callbacks: (() => void)[] = [];
    let cancelCount = 0;
    const runtime = createGridRuntime<
      { kind: "root" },
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      scheduleRepaint: (callback) => {
        callbacks.push(callback);
        return () => {
          cancelCount += 1;
        };
      },
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: { kind: "root" },
    });

    expect(callbacks).toHaveLength(0);

    runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v1",
    });
    runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v2",
    });

    expect(callbacks).toHaveLength(1);

    callbacks[0]!();
    runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v3",
    });

    expect(callbacks).toHaveLength(2);

    runtime.dispose();
    expect(cancelCount).toBe(1);
  });

  it("owns table resize preview and refreshes the renderer model", () => {
    const runtime = createGridRuntime<
      { kind: "root" },
      TestCanvasSurface,
      { kind: "overlay" }
    >();

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: { kind: "root" },
    });

    const rendererModel = runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v1",
    });
    expect(runtime.getTableResizePreview()).toBeNull();
    expect(rendererModel.interactionFrameModel.tableResizePreview).toBeNull();

    const preview = {
      tableId: "table-1",
      bounds: createBounds(0, 0, 2, 2),
    };
    expect(runtime.setTableResizePreview(preview)).toBe(true);
    expect(runtime.getTableResizePreview()).toBe(preview);
    expect(runtime.getRendererModel()).not.toBe(rendererModel);
    expect(
      runtime.getRendererModel()?.interactionFrameModel.tableResizePreview,
    ).toEqual(preview);

    expect(runtime.setTableResizePreview({
      tableId: "table-1",
      bounds: createBounds(0, 0, 2, 2),
    })).toBe(false);

    expect(runtime.setTableResizePreview(null)).toBe(true);
    expect(runtime.getRendererModel()?.interactionFrameModel.tableResizePreview)
      .toBeNull();
  });

  it("owns fill preview and refreshes the renderer model", () => {
    const runtime = createGridRuntime<
      { kind: "root" },
      TestCanvasSurface,
      { kind: "overlay" }
    >();

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: { kind: "root" },
    });

    const rendererModel = runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v1",
    });
    expect(runtime.getFillPreview()).toBeNull();

    const preview = {
      expanded: createBounds(0, 0, 2, 0),
    };
    expect(runtime.setFillPreview(preview)).toBe(true);
    expect(runtime.getFillPreview()).toBe(preview);
    expect(runtime.getRendererModel()).not.toBe(rendererModel);

    expect(runtime.setFillPreview({
      expanded: createBounds(0, 0, 2, 0),
    })).toBe(false);

    expect(runtime.setFillPreview(null)).toBe(true);
    expect(runtime.getFillPreview()).toBeNull();
  });

  it("owns scrollbar overlay visibility timing", () => {
    const hideCallbacks: {
      callback: () => void;
      delayMs: number;
    }[] = [];
    let hideCancelCount = 0;
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      scheduleScrollbarOverlayHide: (callback, delayMs) => {
        hideCallbacks.push({
          callback,
          delayMs,
        });
        return () => {
          hideCancelCount += 1;
        };
      },
      scrollbarOverlayVisibleMs: 123,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: createTestRootElement(),
    });

    expect(runtime.isScrollbarOverlayVisible()).toBe(false);
    expect(runtime.showScrollbarOverlay()).toBe(true);
    expect(runtime.isScrollbarOverlayVisible()).toBe(true);
    expect(hideCallbacks).toHaveLength(1);
    expect(hideCallbacks[0]?.delayMs).toBe(123);

    expect(runtime.showScrollbarOverlay()).toBe(false);
    expect(hideCancelCount).toBe(1);
    expect(hideCallbacks).toHaveLength(2);

    hideCallbacks[1]?.callback();

    expect(runtime.isScrollbarOverlayVisible()).toBe(false);

    runtime.dispose();
    expect(runtime.showScrollbarOverlay()).toBe(false);
  });

  it("scrolls the active cell into view through the runtime", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >();
    const rootElement = createTestRootElement({
      height: 160,
      width: 260,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });

    const rendererModel = runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
      paintCacheKey: "font-v1",
    });
    let viewportChangeCount = 0;
    const syncWindow = () => runtime.syncWindowState({
      chrome,
      cols: 4,
      freeze: rendererModel.frameModel.renderTransaction.freeze,
      layout: rendererModel.frameModel.layout,
      onViewportChange: () => {
        viewportChangeCount += 1;
      },
      rows: 4,
    });
    syncWindow();

    expect(runtime.syncActiveCellIntoView({
      activeCell: {
        col: 0,
        row: 0,
      },
    })).toBe(false);
    expect(syncWindow().model.viewport).toMatchObject({
      scrollLeft: 0,
      scrollTop: 0,
    });

    expect(runtime.syncActiveCellIntoView({
      activeCell: {
        col: 3,
        row: 3,
      },
    })).toBe(true);
    expect(viewportChangeCount).toBe(1);
    expect(syncWindow().model.viewport).toMatchObject({
      scrollLeft: 190,
      scrollTop: 0,
    });
  });

  it("scrolls the session active cell into view through the runtime", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >();
    const rootElement = createTestRootElement({
      height: 160,
      width: 260,
    });
    const activeSelection: SelectionState = {
      activeCell: { row: 3, col: 3 },
      ranges: [{
        start: { row: 3, col: 3 },
        end: { row: 3, col: 3 },
      }],
    };
    const layout = buildGridLayoutMetrics({
      cols: 4,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 4,
    });
    const session = createTestRendererSession({
      selectionState: activeSelection,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });

    bindTestRendererSession(runtime, session);
    const rendererModel = runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout,
      rows: 4,
    });
    expect(rendererModel.gridWindow.renderTransaction.viewport).toMatchObject({
      scrollLeft: 190,
      scrollTop: 0,
    });

    const refreshedModel = runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout,
      rows: 4,
    });
    expect(refreshedModel.gridWindow.renderTransaction.viewport).toMatchObject({
      scrollLeft: 190,
      scrollTop: 0,
    });
  });

  it("follows the selection focus while shift navigation keeps the active cell anchored", () => {
    const scheduledRefreshes = new Set<() => void>();
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      scheduleInteractionRefresh: (callback) => {
        scheduledRefreshes.add(callback);
        return () => scheduledRefreshes.delete(callback);
      },
    });
    const rootElement = createTestRootElement({
      height: 100,
      width: 260,
    });
    const selectionState: SelectionState = {
      activeCell: { row: 0, col: 0 },
      ranges: [{
        start: { row: 0, col: 0 },
        end: { row: 0, col: 0 },
      }],
    };
    let focusCell = { row: 0, col: 0 };
    let invalidate: () => void = () => undefined;
    const layout = buildGridLayoutMetrics({
      cols: 4,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 20,
    });
    const session = createTestRendererSession({
      getFocusCell: () => focusCell,
      gridSize: { cols: 4, rows: 20 },
      selectionState,
    });
    const interaction = createTestRendererInteraction({
      handleGridKey: (input) => {
        if (input.key !== "ArrowDown" || !input.shift) return false;
        focusCell = { row: Math.min(19, focusCell.row + 5), col: 0 };
        selectionState.ranges = [{
          start: { row: 0, col: 0 },
          end: focusCell,
        }];
        invalidate();
        return true;
      },
    });
    const invalidation: GridRendererInvalidationSource = {
      subscribeRendererInvalidation: (listener) => {
        invalidate = listener;
        return () => undefined;
      },
    };

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    bindTestRendererSession(runtime, session, {
      interaction,
      invalidation,
    });
    runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout,
      rows: 20,
    });

    rootElement.dispatch("keydown", {
      key: "ArrowDown",
      kind: "keyboard",
      preventDefault: vi.fn(),
      shiftKey: true,
    } satisfies TestKeyboardEvent);

    expect(selectionState.activeCell).toEqual({ row: 0, col: 0 });
    expect(scheduledRefreshes.size).toBe(1);
    const [firstRefresh] = scheduledRefreshes;
    scheduledRefreshes.clear();
    firstRefresh?.();
    const firstShiftScrollTop =
      runtime.getRendererModel()?.gridWindow.renderTransaction.viewport.scrollTop
      ?? 0;
    expect(firstShiftScrollTop).toBeGreaterThan(0);

    rootElement.dispatch("keydown", {
      key: "ArrowDown",
      kind: "keyboard",
      preventDefault: vi.fn(),
      shiftKey: true,
    } satisfies TestKeyboardEvent);
    const [secondRefresh] = scheduledRefreshes;
    scheduledRefreshes.clear();
    secondRefresh?.();
    const secondShiftScrollTop =
      runtime.getRendererModel()?.gridWindow.renderTransaction.viewport.scrollTop
      ?? 0;
    expect(secondShiftScrollTop).toBeGreaterThan(firstShiftScrollTop);

    const unrelatedRefreshModel = runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout,
      rows: 20,
    });
    expect(unrelatedRefreshModel.gridWindow.renderTransaction.viewport.scrollTop)
      .toBe(secondShiftScrollTop);
  });

  it("does not scroll the active cell into view from a zero-sized measurement", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getViewportFallbackSize: () => ({
        height: 160,
        width: 260,
      }),
    });
    const rootElement = createTestRootElement({
      height: 0,
      width: 260,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    bindTestRendererSession(runtime, createTestRendererSession());
    const rendererModel = runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout: buildGridLayoutMetrics({
        cols: 4,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 4,
      }),
      rows: 4,
    });

    expect(rendererModel.gridWindow.renderTransaction.viewport).toMatchObject({
      scrollLeft: 0,
      scrollTop: 0,
    });
  });

  it("binds canvas surface events and cursor through the runtime", () => {
    const runtime = createGridRuntime<
      { kind: "root" },
      TestCanvasSurface,
      { kind: "overlay" },
      TestPointerEvent,
      TestMouseEvent,
      TestPointerEvent
    >();
    const canvasElement = createTestCanvasSurface();
    const pointerEvents: TestPointerEvent[] = [];
    const mouseEvents: TestMouseEvent[] = [];

    runtime.mount({
      canvasElement,
      rootElement: { kind: "root" },
    });
    runtime.attachSurfaceController(createTestSurfaceController({
      mouseEvents,
      pointerEvents,
      surfaceCursor: "crosshair",
    }));

    expect(canvasElement.style.cursor).toBe("crosshair");

    const pointerEvent = { kind: "pointer-event" } as const;
    const mouseEvent = { kind: "mouse-event" } as const;

    canvasElement.dispatch("pointerdown", pointerEvent);
    canvasElement.dispatch("pointermove", pointerEvent);
    canvasElement.dispatch("dblclick", mouseEvent);
    canvasElement.dispatch("contextmenu", mouseEvent);

    expect(pointerEvents).toEqual([pointerEvent, pointerEvent]);
    expect(mouseEvents).toEqual([mouseEvent, mouseEvent]);

    const nextPointerEvents: TestPointerEvent[] = [];
    runtime.attachSurfaceController(createTestSurfaceController({
      pointerEvents: nextPointerEvents,
      surfaceCursor: null,
    }));

    expect(canvasElement.style.cursor).toBe("");

    canvasElement.dispatch("pointerdown", pointerEvent);
    expect(pointerEvents).toHaveLength(2);
    expect(nextPointerEvents).toEqual([pointerEvent]);

    runtime.dispose();
    canvasElement.dispatch("pointerdown", pointerEvent);
    expect(nextPointerEvents).toHaveLength(1);
  });

  it("binds root and global interaction events through the runtime", () => {
    const documentTarget = createTestEventTarget();
    const windowTarget = createTestEventTarget();
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" },
      TestPointerEvent,
      TestMouseEvent,
      TestWindowPointerEvent,
      TestRootMouseEvent,
      TestWindowMouseEvent,
      TestKeyboardEvent
    >({
      getGlobalEventTarget: (target) =>
        target === "document" ? documentTarget : windowTarget,
      shouldHandleRootInteractionEvent: (event) =>
        !(event as TestRootMouseEvent).blocked,
    });
    const rootElement = createTestRootElement();
    const rootMouseEvents: TestRootMouseEvent[] = [];
    const windowMouseEvents: TestWindowMouseEvent[] = [];
    const keyboardEvents: TestKeyboardEvent[] = [];
    const windowPointerEvents: TestWindowPointerEvent[] = [];
    let windowBlurCount = 0;

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    runtime.attachRootInteractionController(createTestRootInteractionController({
      keyboardEvents,
      rootMouseEvents,
      windowBlur: () => {
        windowBlurCount += 1;
      },
      windowMouseEvents,
      windowPointerEvents,
    }));

    const rootMouseEvent = { kind: "root-mouse" } as const;
    const windowMouseEvent = { kind: "window-mouse" } as const;
    const keyboardEvent = { kind: "keyboard" } as const;
    const windowPointerEvent = { kind: "window-pointer" } as const;

    rootElement.dispatch("mousedown", rootMouseEvent);
    rootElement.dispatch("mousemove", rootMouseEvent);
    rootElement.dispatch("dblclick", rootMouseEvent);
    rootElement.dispatch("contextmenu", rootMouseEvent);
    rootElement.dispatch("mousedown", {
      cancelBubble: true,
      kind: "root-mouse",
    } satisfies TestRootMouseEvent);
    rootElement.dispatch("mousedown", {
      blocked: true,
      kind: "root-mouse",
    } satisfies TestRootMouseEvent);
    documentTarget.dispatch("mousemove", windowMouseEvent);
    documentTarget.dispatch("mouseup", windowMouseEvent);
    documentTarget.dispatch("keydown", keyboardEvent);
    documentTarget.dispatch("pointermove", windowPointerEvent);
    documentTarget.dispatch("pointerup", windowPointerEvent);
    documentTarget.dispatch("pointercancel", windowPointerEvent);
    windowTarget.dispatch("blur");

    expect(rootMouseEvents).toEqual([
      rootMouseEvent,
      rootMouseEvent,
      rootMouseEvent,
      rootMouseEvent,
    ]);
    expect(windowMouseEvents).toEqual([
      windowMouseEvent,
      windowMouseEvent,
    ]);
    expect(keyboardEvents).toEqual([keyboardEvent]);
    expect(windowPointerEvents).toEqual([
      windowPointerEvent,
      windowPointerEvent,
      windowPointerEvent,
    ]);
    expect(windowBlurCount).toBe(1);

    const nextRootMouseEvents: TestRootMouseEvent[] = [];
    runtime.attachRootInteractionController(createTestRootInteractionController({
      rootMouseEvents: nextRootMouseEvents,
    }));
    rootElement.dispatch("mousedown", rootMouseEvent);

    expect(rootMouseEvents).toHaveLength(4);
    expect(nextRootMouseEvents).toEqual([rootMouseEvent]);

    runtime.dispose();
    rootElement.dispatch("mousedown", rootMouseEvent);
    expect(nextRootMouseEvents).toHaveLength(1);
  });

  it("binds root scroll and scrollbar events through the runtime", () => {
    const documentTarget = createTestEventTarget();
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getGlobalEventTarget: (target) =>
        target === "document" ? documentTarget : null,
      shouldHandleRootInteractionEvent: (event) =>
        !(event as TestRootScrollEvent).blocked,
    });
    const rootElement = createTestRootElement();
    const wheelEvents: TestRootScrollEvent[] = [];
    const pointerEvents: TestRootScrollEvent[] = [];

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    runtime.attachScrollInteractionController(createTestScrollInteractionController({
      pointerEvents,
      wheelEvents,
    }));

    const wheelEvent = { kind: "root-scroll" } as const;
    const pointerEvent = { kind: "root-scroll" } as const;

    rootElement.dispatch("wheel", wheelEvent);
    rootElement.dispatch("pointerdown", pointerEvent);
    rootElement.dispatch("wheel", {
      blocked: true,
      kind: "root-scroll",
    } satisfies TestRootScrollEvent);
    documentTarget.dispatch("pointermove", pointerEvent);
    documentTarget.dispatch("pointerup", pointerEvent);
    documentTarget.dispatch("pointercancel", pointerEvent);

    expect(wheelEvents).toEqual([wheelEvent]);
    expect(pointerEvents).toEqual([
      pointerEvent,
      pointerEvent,
      pointerEvent,
      pointerEvent,
    ]);

    const nextWheelEvents: TestRootScrollEvent[] = [];
    runtime.attachScrollInteractionController(createTestScrollInteractionController({
      wheelEvents: nextWheelEvents,
    }));
    rootElement.dispatch("wheel", wheelEvent);

    expect(wheelEvents).toHaveLength(1);
    expect(nextWheelEvents).toEqual([wheelEvent]);

    runtime.dispose();
    rootElement.dispatch("wheel", wheelEvent);
    expect(nextWheelEvents).toHaveLength(1);
  });

  it("binds root keyboard and clipboard events through the runtime", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" },
      TestPointerEvent,
      TestMouseEvent,
      TestWindowPointerEvent,
      TestRootMouseEvent,
      TestWindowMouseEvent,
      TestKeyboardEvent,
      TestClipboardEvent
    >({
      shouldHandleRootInteractionEvent: (event) =>
        !(event as TestKeyboardEvent | TestClipboardEvent).blocked,
    });
    const rootElement = createTestRootElement();
    const keyboardEvents: TestKeyboardEvent[] = [];
    const clipboardEvents: TestClipboardEvent[] = [];

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    runtime.attachKeyboardClipboardController(
      createTestKeyboardClipboardController({
        clipboardEvents,
        keyboardEvents,
      }),
    );

    const keyboardEvent = { kind: "keyboard" } as const;
    const clipboardEvent = { kind: "clipboard" } as const;

    rootElement.dispatch("keydown", keyboardEvent);
    rootElement.dispatch("copy", clipboardEvent);
    rootElement.dispatch("cut", clipboardEvent);
    rootElement.dispatch("paste", clipboardEvent);
    rootElement.dispatch("keydown", {
      blocked: true,
      kind: "keyboard",
    } satisfies TestKeyboardEvent);

    expect(keyboardEvents).toEqual([keyboardEvent]);
    expect(clipboardEvents).toEqual([
      clipboardEvent,
      clipboardEvent,
      clipboardEvent,
    ]);

    const nextKeyboardEvents: TestKeyboardEvent[] = [];
    runtime.attachKeyboardClipboardController(
      createTestKeyboardClipboardController({
        keyboardEvents: nextKeyboardEvents,
      }),
    );
    rootElement.dispatch("keydown", keyboardEvent);

    expect(keyboardEvents).toHaveLength(1);
    expect(nextKeyboardEvents).toEqual([keyboardEvent]);

    runtime.dispose();
    rootElement.dispatch("keydown", keyboardEvent);
    expect(nextKeyboardEvents).toHaveLength(1);
  });

  it("creates root keyboard and clipboard handlers from the renderer session", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" },
      TestPointerEvent,
      TestMouseEvent,
      TestWindowPointerEvent,
      TestRootMouseEvent,
      TestWindowMouseEvent,
      TestKeyboardEvent,
      TestClipboardEvent
    >();
    const rootElement = createTestRootElement();
    const clipboardMimeType = "application/x-msheet-test";
    const handleGridKey = vi.fn(() => true);
    const copy = vi.fn();
    const cut = vi.fn();
    const paste = vi.fn();
    const pasteClipboardPayload = vi.fn();
    const pasteText = vi.fn();
    const clipboardPayload = {
      clipboard: {
        bounds: createBounds(0, 0, 0, 1),
        cells: {},
        sourceSheetId: "sheet-1",
        sourceSheetName: "Sheet1",
      },
      clipboardMode: "copy" as const,
    };
    const session = createTestRendererSession({
      copy,
      copySelectionAsTSV: () => "A1\tB1",
      cut,
      getClipboardMimeType: () => clipboardMimeType,
      getClipboardPayload: () => clipboardPayload,
      paste,
      pasteClipboardPayload,
      pasteText,
    });
    const interaction = createTestRendererInteraction({
      handleGridKey,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    bindTestRendererSession(runtime, session, {
      interaction,
    });
    runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout: buildGridLayoutMetrics({
        cols: 4,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 4,
      }),
      rows: 4,
    });
    const keyPreventDefault = vi.fn();
    rootElement.dispatch("keydown", {
      code: "KeyB",
      ctrlKey: true,
      key: "b",
      kind: "keyboard",
      preventDefault: keyPreventDefault,
      shiftKey: true,
    } satisfies TestKeyboardEvent);
    expect(handleGridKey).toHaveBeenCalledWith({
      alt: false,
      code: "KeyB",
      ctrl: true,
      key: "b",
      meta: false,
      shift: true,
    });
    expect(keyPreventDefault).toHaveBeenCalledTimes(1);

    const copyEvent = createTestClipboardEvent();
    rootElement.dispatch("copy", copyEvent);
    expect(copy).toHaveBeenCalledTimes(1);
    expect(copyEvent.getWrittenData()).toEqual({
      "text/plain": "A1\tB1",
      [clipboardMimeType]: JSON.stringify(clipboardPayload),
    });
    expect(copyEvent.preventDefault).toHaveBeenCalledTimes(1);

    const cutEvent = createTestClipboardEvent();
    rootElement.dispatch("cut", cutEvent);
    expect(cut).toHaveBeenCalledTimes(1);
    expect(cutEvent.getWrittenData()["text/plain"]).toBe("A1\tB1");
    expect(cutEvent.preventDefault).toHaveBeenCalledTimes(1);

    const richPayload = { cells: [[2]] };
    const richPasteEvent = createTestClipboardEvent({
      [clipboardMimeType]: JSON.stringify(richPayload),
    });
    rootElement.dispatch("paste", richPasteEvent);
    expect(pasteClipboardPayload).toHaveBeenCalledWith(richPayload);
    expect(pasteText).not.toHaveBeenCalled();
    expect(paste).not.toHaveBeenCalled();
    expect(richPasteEvent.preventDefault).toHaveBeenCalledTimes(1);

    const textPasteEvent = createTestClipboardEvent({
      "text/plain": "plain",
    });
    rootElement.dispatch("paste", textPasteEvent);
    expect(pasteText).toHaveBeenCalledWith("plain");
    expect(textPasteEvent.preventDefault).toHaveBeenCalledTimes(1);
  });

  it("measures viewport size and binds resize through the window controller", () => {
    const windowTarget = createTestEventTarget();
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getGlobalEventTarget: (target) =>
        target === "window" ? windowTarget : null,
      getViewportFallbackSize: () => ({
        height: 456,
        width: 123,
      }),
    });
    const rootElement = createTestRootElement({
      height: 180,
      width: 320,
    });
    const layout = buildGridLayoutMetrics({
      cols: 4,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 4,
    });
    let viewportChanges = 0;
    const syncWindowState = () =>
      runtime.syncWindowState({
        chrome,
        cols: 4,
        layout,
        onViewportChange: () => {
          viewportChanges += 1;
        },
        rows: 4,
      });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });

    expect(runtime.measureViewportSize()).toEqual({
      height: 180,
      width: 320,
    });
    expect(runtime.getViewportFallbackSize()).toEqual({
      height: 456,
      width: 123,
    });

    expect(syncWindowState().model.renderTransaction.viewport).toMatchObject({
      height: 180,
      width: 320,
    });
    expect(viewportChanges).toBe(0);

    rootElement.setSize({
      height: 240,
      width: 480,
    });
    windowTarget.dispatch("resize");

    expect(viewportChanges).toBe(1);
    expect(syncWindowState().model.renderTransaction.viewport).toMatchObject({
      height: 240,
      width: 480,
    });

    const nextRootElement = createTestRootElement({
      height: 300,
      width: 600,
    });
    runtime.attachRootElement(nextRootElement);

    expect(viewportChanges).toBe(2);
    expect(syncWindowState().model.renderTransaction.viewport).toMatchObject({
      height: 300,
      width: 600,
    });

    runtime.dispose();
    nextRootElement.setSize({
      height: 360,
      width: 720,
    });
    windowTarget.dispatch("resize");
    expect(viewportChanges).toBe(2);
  });

  it("syncs host state through the runtime", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" },
      TestPointerEvent,
      TestMouseEvent,
      TestWindowPointerEvent,
      TestRootMouseEvent,
      TestWindowMouseEvent,
      TestKeyboardEvent,
      TestClipboardEvent
    >();
    const rootElement = createTestRootElement();
    const canvasElement = createTestCanvasSurface();
    const keyboardEvents: TestKeyboardEvent[] = [];
    const rootMouseEvents: TestRootMouseEvent[] = [];
    const surfacePointerEvents: TestPointerEvent[] = [];
    const scrollEvents: { scrollLeft: number; scrollTop: number }[] = [];
    let wheelPreventDefaultCount = 0;

    runtime.mount({
      canvasElement,
      rootElement,
    });

    runtime.syncHostState({
      isEditingCell: true,
      interactionSystem: createTestRootInteractionSystem({
        rootMouseEvents,
        surfaceCursor: "crosshair",
        surfacePointerEvents,
      }),
      keyboardClipboardController: createTestKeyboardClipboardController({
        keyboardEvents,
      }),
      scrollController: createTestRootScrollController({
        scrollEvents,
      }),
      virtualScrollController: createTestVirtualScrollController({
        nextScroll: {
          scrollLeft: 12,
          scrollTop: 34,
        },
      }),
    });

    expect(rootElement.getFocusCount()).toBe(0);
    expect(canvasElement.style.cursor).toBe("crosshair");

    const keyboardEvent = { kind: "keyboard" } as const;
    const rootMouseEvent = { kind: "root-mouse" } as const;
    const pointerEvent = { kind: "pointer-event" } as const;
    const wheelEvent = {
      deltaMode: 0,
      deltaX: 4,
      deltaY: 8,
      preventDefault: () => {
        wheelPreventDefaultCount += 1;
      },
      shiftKey: false,
    } as const;

    rootElement.dispatch("keydown", keyboardEvent);
    rootElement.dispatch("mousedown", rootMouseEvent);
    rootElement.dispatch("wheel", wheelEvent);
    canvasElement.dispatch("pointerdown", pointerEvent);

    expect(keyboardEvents).toEqual([keyboardEvent]);
    expect(rootMouseEvents).toEqual([rootMouseEvent]);
    expect(surfacePointerEvents).toEqual([pointerEvent]);
    expect(wheelPreventDefaultCount).toBe(1);
    expect(scrollEvents).toEqual([{
      scrollLeft: 12,
      scrollTop: 34,
    }]);

    runtime.syncHostState({
      isEditingCell: false,
      interactionSystem: null,
      keyboardClipboardController: null,
      scrollController: null,
      virtualScrollController: null,
    });

    expect(rootElement.getFocusCount()).toBe(1);
    expect(canvasElement.style.cursor).toBe("");

    runtime.dispose();
    runtime.syncHostState({
      isEditingCell: false,
      interactionSystem: createTestRootInteractionSystem({
        rootMouseEvents,
        surfaceCursor: "crosshair",
        surfacePointerEvents,
      }),
      keyboardClipboardController: createTestKeyboardClipboardController({
        keyboardEvents,
      }),
      scrollController: createTestRootScrollController({
        scrollEvents,
      }),
      virtualScrollController: createTestVirtualScrollController({
        nextScroll: {
          scrollLeft: 56,
          scrollTop: 78,
        },
      }),
    });
    expect(rootElement.getFocusCount()).toBe(1);
  });

  it("creates and syncs the interaction system from the runtime renderer model", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" },
      TestPointerEvent,
      TestMouseEvent,
      TestWindowPointerEvent,
      TestRootMouseEvent,
      TestWindowMouseEvent,
      TestKeyboardEvent,
      TestClipboardEvent
    >();
    const rootElement = createTestRootElement();
    const canvasElement = createTestCanvasSurface();
    const rootMouseEvents: TestRootMouseEvent[] = [];
    const surfacePointerEvents: TestPointerEvent[] = [];
    const rootSystem = createTestRootInteractionSystem({
      rootMouseEvents,
      surfaceCursor: "crosshair",
      surfacePointerEvents,
    });

    runtime.mount({
      canvasElement,
      rootElement,
    });
    runtime.update({
      input: createRendererInput(),
    });

    const surfaceInteractionModel = runtime.createSurfaceInteractionModel({
      cols: 4,
      rows: 4,
    });
    expect(surfaceInteractionModel.surfaceInteraction.selection).toBe(selection);

    const rootInteractionModel = runtime.syncInteractionSystem({
      autofillDragController: {},
      interactionControllers: {
        header: rootSystem.header,
        surface: rootSystem.surface,
      },
      resizeDragController: {},
      tableResizeDragController: {},
    });
    expect(rootInteractionModel?.rootInteractionSystem.header).toBe(
      rootSystem.header,
    );

    const rootMouseEvent = { kind: "root-mouse" } as const;
    const pointerEvent = { kind: "pointer-event" } as const;
    rootElement.dispatch("mousedown", rootMouseEvent);
    canvasElement.dispatch("pointerdown", pointerEvent);

    expect(rootMouseEvents).toEqual([rootMouseEvent]);
    expect(surfacePointerEvents).toEqual([pointerEvent]);

    runtime.syncHostState({
      isEditingCell: true,
      keyboardClipboardController: null,
    });
    rootElement.dispatch("mousedown", rootMouseEvent);
    expect(rootMouseEvents).toEqual([rootMouseEvent, rootMouseEvent]);

    expect(runtime.syncInteractionSystem(null)).toBeNull();
    rootElement.dispatch("mousedown", rootMouseEvent);
    expect(rootMouseEvents).toHaveLength(2);
  });

  it("assembles and syncs the interaction system from host actions", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" },
      TestPointerEvent,
      TestMouseEvent,
      TestWindowPointerEvent,
      TestRootMouseEvent,
      TestWindowMouseEvent,
      TestKeyboardEvent,
      TestClipboardEvent
    >({
      getViewportFallbackSize: () => ({
        height: 160,
        width: 260,
      }),
    });
    const rootElement = createTestRootElement({
      height: 160,
      width: 260,
    });
    const canvasElement = createTestCanvasSurface();
    const focusGrid = vi.fn();
    const selectColumnHeader = vi.fn(() => true);
    const session = createTestRendererSession({
      selectColumnHeader,
    });
    const interaction = createTestRendererInteraction({
      focusGrid,
    });

    runtime.mount({
      canvasElement,
      rootElement,
    });
    bindTestRendererSession(runtime, session, {
      interaction,
    });
    runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout: buildGridLayoutMetrics({
        cols: 4,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 4,
      }),
      rows: 4,
    });

    const rootInteractionModel = runtime.syncInteractionHostActions();
    expect(rootInteractionModel?.rootInteractionSystem.header).toBeTruthy();

    rootElement.dispatch("mousedown", createTestHeaderMouseEvent({
      clientX: chrome.rowHeaderWidth + 50,
      clientY: 8,
    }));
    expect(selectColumnHeader).toHaveBeenCalledWith(0, 4, false, false);
    expect(focusGrid).toHaveBeenCalledTimes(1);
    expect(rootElement.getFocusCount()).toBe(1);

    expect(runtime.syncInteractionHostActions(null)).toBeNull();
    rootElement.dispatch("mousedown", createTestHeaderMouseEvent({
      clientX: chrome.rowHeaderWidth + 50,
      clientY: 8,
    }));
    expect(selectColumnHeader).toHaveBeenCalledTimes(1);
  });

  it("owns body overlay cursor updates through runtime handlers", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >();
    const canvasElement = createTestCanvasSurface();

    runtime.mount({
      canvasElement,
      rootElement: createTestRootElement({
        height: 160,
        width: 260,
      }),
    });
    runtime.update({
      input: createRendererInput(),
    });

    const bodyOverlay = runtime.createBodyOverlayInteractionHandlers();

    bodyOverlay.onPointerMove(createTestBodyOverlayPointerEvent({
      clientX: chrome.rowHeaderWidth + 100 - 1,
      clientY: chrome.columnHeaderHeight + 24 - 1,
    }));
    expect(canvasElement.style.cursor).toBe("crosshair");

    bodyOverlay.onPointerLeave();
    expect(canvasElement.style.cursor).toBe("");
  });

  it("owns autofill drag preview and commit through runtime handlers", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" },
      TestPointerEvent,
      TestMouseEvent,
      TestWindowPointerEvent,
      TestRootMouseEvent,
      TestWindowMouseEvent,
      TestKeyboardEvent,
      TestClipboardEvent
    >();
    const autofillSelectionTo = vi.fn();
    const getAutofillPlan = vi.fn((target: CellCoord) => {
      const expanded = createBounds(0, 0, target.row, target.col);
      return {
        direction: "down" as const,
        expanded,
        extension: expanded,
        source: createBounds(0, 0, 0, 0),
      };
    });
    const rootElement = createTestRootElement({
      height: 160,
      width: 260,
    });
    const session = createTestRendererSession({
      autofillSelectionTo,
      getAutofillPlan,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    bindTestRendererSession(runtime, session);
    runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout: buildGridLayoutMetrics({
        cols: 4,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 4,
      }),
      rows: 4,
    });

    const surfaceInteractionModel = runtime.createSurfaceInteractionModel({
      cols: 4,
      rows: 4,
    });
    expect(
      surfaceInteractionModel.surfaceInteraction.startFillDrag(7),
    ).toBe(true);
    expect(rootElement.getFocusCount()).toBe(1);
    expect(runtime.getFillPreview()).toBeNull();

    const autofillDragController = runtime.getAutofillDragController();
    autofillDragController.onWindowPointerMove?.({
      clientX: chrome.rowHeaderWidth + 200 + 1,
      clientY: chrome.columnHeaderHeight + 48 + 1,
      kind: "window-pointer",
      pointerId: 7,
    });
    expect(runtime.getFillPreview()).toMatchObject({
      expanded: createBounds(0, 0, 2, 2),
    });

    autofillDragController.onWindowPointerUp?.({
      clientX: chrome.rowHeaderWidth + 300 + 1,
      clientY: chrome.columnHeaderHeight + 72 + 1,
      kind: "window-pointer",
      pointerId: 7,
    });
    expect(autofillSelectionTo).toHaveBeenCalledWith({ row: 3, col: 3 });
    expect(runtime.getFillPreview()).toBeNull();
  });

  it("owns table resize drag preview and commit through runtime handlers", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" },
      TestPointerEvent,
      TestMouseEvent,
      TestWindowPointerEvent,
      TestRootMouseEvent,
      TestWindowMouseEvent,
      TestKeyboardEvent,
      TestClipboardEvent
    >();
    const resizeTable = vi.fn();
    const rootElement = createTestRootElement({
      height: 160,
      width: 520,
    });
    const session = createTestRendererSession({
      resizeTable,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    bindTestRendererSession(runtime, session);
    runtime.updateSessionFrame({
      chrome,
      cols: 6,
      layout: buildGridLayoutMetrics({
        cols: 6,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 8,
      }),
      rows: 8,
    });

    const surfaceInteractionModel = runtime.createSurfaceInteractionModel({
      cols: 6,
      rows: 8,
    });
    const table = createTestTable();
    expect(
      surfaceInteractionModel.surfaceInteraction.startTableResizeDrag(table, 7),
    ).toBe(true);
    expect(rootElement.getFocusCount()).toBe(1);
    expect(rootElement.style.cursor).toBe("nwse-resize");
    expect(runtime.getTableResizePreview()).toEqual({
      tableId: table.id,
      bounds: createBounds(0, 0, 3, 2),
    });

    const tableResizeDragController = runtime.getTableResizeDragController();
    tableResizeDragController.onWindowPointerMove?.({
      clientX: chrome.rowHeaderWidth + 351,
      clientY: chrome.columnHeaderHeight + 110,
      kind: "window-pointer",
      pointerId: 7,
    });
    expect(runtime.getTableResizePreview()).toEqual({
      tableId: table.id,
      bounds: createBounds(0, 0, 4, 3),
    });

    tableResizeDragController.onWindowPointerUp?.({
      clientX: chrome.rowHeaderWidth + 351,
      clientY: chrome.columnHeaderHeight + 110,
      kind: "window-pointer",
      pointerId: 7,
    });
    expect(resizeTable).toHaveBeenCalledWith(
      table.id,
      createBounds(0, 0, 4, 3),
    );
    expect(runtime.getTableResizePreview()).toBeNull();
    expect(rootElement.style.cursor).toBe("");
  });

  it("owns body double click and context menu target derivation through runtime handlers", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getViewportFallbackSize: () => ({
        height: 160,
        width: 260,
      }),
    });
    const closeContextMenu = vi.fn();
    const doubleClickCell = vi.fn(() => true);
    const focusEditor = vi.fn();
    const focusGrid = vi.fn();
    const openContextMenu = vi.fn();
    const prepareBodyContextMenuSelection = vi.fn(() => true);
    const rootElement = createTestRootElement({
      height: 160,
      width: 260,
    });
    const session = createTestRendererSession({
      doubleClickCell,
      prepareBodyContextMenuSelection,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    bindTestRendererSession(runtime, session);
    runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout: buildGridLayoutMetrics({
        cols: 4,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 4,
      }),
      rows: 4,
    });

    const body = runtime.createBodyInteractionHandlers({
      closeContextMenu,
      focusEditor,
      focusGrid,
      openContextMenu,
    });
    const event = createTestBodyMouseEvent({
      clientX: chrome.rowHeaderWidth + 100 + 1,
      clientY: chrome.columnHeaderHeight + 1,
    });

    body.onDoubleClick(event);
    expect(closeContextMenu).toHaveBeenCalledTimes(1);
    expect(doubleClickCell).toHaveBeenCalledWith({ row: 0, col: 1 });
    expect(focusEditor).toHaveBeenCalledTimes(1);

    body.onContextMenu(event);
    expect(prepareBodyContextMenuSelection).toHaveBeenCalledWith(
      { row: 0, col: 1 },
      false,
    );
    expect(event.preventDefault).toHaveBeenCalledTimes(1);
    expect(focusGrid).toHaveBeenCalledTimes(1);
    expect(rootElement.getFocusCount()).toBe(1);
    expect(openContextMenu).toHaveBeenCalledWith({
      kind: "cell",
      x: chrome.rowHeaderWidth + 100 + 1,
      y: chrome.columnHeaderHeight + 1,
    });
  });

  it("suppresses body double clicks on runtime-owned table selection hits", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >();
    const focusEditor = vi.fn();
    const event = createTestBodyMouseEvent({
      clientX: chrome.rowHeaderWidth + 1,
      clientY: chrome.columnHeaderHeight + 1,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: createTestRootElement({
        height: 160,
        width: 260,
      }),
    });
    runtime.update({
      input: createRendererInput({
        tables: [createTestTable()],
      }),
    });

    runtime.createBodyInteractionHandlers({
      closeContextMenu: vi.fn(),
      focusEditor,
      focusGrid: vi.fn(),
      openContextMenu: vi.fn(),
    }).onDoubleClick(event);

    expect(event.preventDefault).toHaveBeenCalledTimes(1);
    expect(focusEditor).not.toHaveBeenCalled();
  });

  it("owns table selection cursor and pointer down handling through runtime handlers", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >();
    const canvasElement = createTestCanvasSurface();
    const focusGrid = vi.fn();
    const rootElement = createTestRootElement({
      height: 160,
      width: 260,
    });
    const selectTableRange = vi.fn(() => true);
    const session = createTestRendererSession({
      selectTableRange,
      tables: {
        "table-1": createTestTable(),
      },
    });

    runtime.mount({
      canvasElement,
      rootElement,
    });
    bindTestRendererSession(runtime, session);
    runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout: buildGridLayoutMetrics({
        cols: 4,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 4,
      }),
      rows: 4,
    });

    const tableSelection = runtime.createTableSelectionInteractionHandlers({
      focusGrid,
    });
    const pointerEvent = createTestTableSelectionPointerEvent({
      clientX: chrome.rowHeaderWidth + 1,
      clientY: chrome.columnHeaderHeight + 1,
    });

    expect(tableSelection.isTableSelectionEvent(pointerEvent)).toBe(true);

    tableSelection.onPointerMove(pointerEvent);
    expect(canvasElement.style.cursor).toBe("cell");

    expect(tableSelection.onPointerDown(pointerEvent)).toBe(true);
    expect(pointerEvent.preventDefault).toHaveBeenCalledTimes(1);
    expect(selectTableRange).toHaveBeenCalledWith(
      createBounds(1, 0, 3, 2),
      false,
    );
    expect(focusGrid).toHaveBeenCalledTimes(1);
    expect(rootElement.getFocusCount()).toBe(1);

    tableSelection.onPointerLeave();
    expect(canvasElement.style.cursor).toBe("");
  });

  it("owns cell pointer drag lifecycle through runtime handlers", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >();
    const closeContextMenu = vi.fn();
    const focusGrid = vi.fn();
    const pointerDownOnCell = vi.fn(() => true);
    const pointerMoveToCell = vi.fn();
    const pointerUp = vi.fn();
    const captureTarget = createTestPointerCaptureTarget();
    const session = createTestRendererSession({
    });
    const interaction = createTestRendererInteraction({
      pointerDownOnCell,
      pointerMoveToCell,
      pointerUp,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: createTestRootElement({
        height: 160,
        width: 260,
      }),
    });
    bindTestRendererSession(runtime, session, {
      interaction,
    });
    runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout: buildGridLayoutMetrics({
        cols: 4,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 4,
      }),
      rows: 4,
    });

    const cellPointer = runtime.createCellPointerInteractionHandlers({
      closeContextMenu,
      focusGrid,
      getEditorRestoreTarget: () => null,
      restoreEditorFocus: vi.fn(),
    });
    const pointerDown = createTestCellPointerEvent({
      clientX: chrome.rowHeaderWidth + 1,
      clientY: chrome.columnHeaderHeight + 1,
      currentTarget: captureTarget,
      pointerId: 9,
      shiftKey: true,
    });

    expect(cellPointer.onPointerDown(pointerDown)).toBe(true);
    expect(closeContextMenu).toHaveBeenCalledTimes(1);
    expect(pointerDown.preventDefault).toHaveBeenCalledTimes(1);
    expect(pointerDownOnCell).toHaveBeenCalledWith({ row: 0, col: 0 }, true, false);
    expect(focusGrid).toHaveBeenCalledTimes(1);
    expect(captureTarget.setPointerCapture).toHaveBeenCalledWith(9);

    cellPointer.onWindowPointerMove({
      clientX: chrome.rowHeaderWidth + 100 + 1,
      clientY: chrome.columnHeaderHeight + 24 + 1,
      pointerId: 9,
    });
    cellPointer.onWindowPointerUp({
      clientX: chrome.rowHeaderWidth + 200 + 1,
      clientY: chrome.columnHeaderHeight + 48 + 1,
      pointerId: 9,
    });

    expect(pointerMoveToCell).toHaveBeenCalledTimes(2);
    expect(pointerMoveToCell).toHaveBeenNthCalledWith(1, { row: 1, col: 1 });
    expect(pointerMoveToCell).toHaveBeenNthCalledWith(2, { row: 2, col: 2 });
    expect(pointerUp).toHaveBeenCalledTimes(1);
    expect(captureTarget.releasePointerCapture).toHaveBeenCalledWith(9);
  });

  it("coalesces cell pointer invalidations to the interaction frame", () => {
    const scheduledRefreshes = new Set<() => void>();
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" },
      ReturnType<typeof createTestCellPointerEvent>,
      TestMouseEvent,
      TestWindowPointerEvent
    >({
      getViewportFallbackSize: () => ({
        height: 160,
        width: 260,
      }),
      scheduleInteractionRefresh: (callback) => {
        scheduledRefreshes.add(callback);
        return () => {
          scheduledRefreshes.delete(callback);
        };
      },
    });
    const invalidationRef: { current: (() => void) | null } = {
      current: null,
    };
    const invalidation: GridRendererInvalidationSource = {
      subscribeRendererInvalidation: (listener) => {
        invalidationRef.current = listener;
        return () => {
          invalidationRef.current = null;
        };
      },
    };
    const pointerDownOnCell = vi.fn(() => {
      invalidationRef.current?.();
      invalidationRef.current?.();
      return true;
    });
    const rootElement = createTestRootElement({
      height: 160,
      width: 260,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    bindTestRendererSession(runtime, createTestRendererSession(), {
      interaction: createTestRendererInteraction({ pointerDownOnCell }),
      invalidation,
    });
    const initialModel = runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout: buildGridLayoutMetrics({
        cols: 4,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 4,
      }),
      rows: 4,
    });
    const pointer = runtime.createCellPointerInteractionHandlers({
      closeContextMenu: vi.fn(),
      focusGrid: vi.fn(),
      getEditorRestoreTarget: () => null,
      restoreEditorFocus: vi.fn(),
    });

    expect(pointer.onPointerDown(createTestCellPointerEvent({
      clientX: chrome.rowHeaderWidth + 1,
      clientY: chrome.columnHeaderHeight + 1,
    }))).toBe(true);

    expect(pointerDownOnCell).toHaveBeenCalledTimes(1);
    expect(scheduledRefreshes.size).toBe(1);
    expect(runtime.getRendererModel()).toBe(initialModel);

    const [scheduledRefresh] = scheduledRefreshes;
    scheduledRefreshes.clear();
    scheduledRefresh?.();

    expect(runtime.getRendererModel()).not.toBe(initialModel);
    expect(scheduledRefreshes.size).toBe(0);
  });

  it("restores editor focus from renderer-owned formula reference drags", async () => {
    const editorTarget = {
      focus: vi.fn(),
      isConnected: true,
      matches: vi.fn(() => true),
      setSelectionRange: vi.fn(),
    };
    const documentTarget = {
      ...createTestEventTarget(),
      activeElement: editorTarget,
    };
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getGlobalEventTarget: (target) =>
        target === "document" ? documentTarget : null,
    });
    const canvasElement = createTestCanvasSurface();
    const focusGrid = vi.fn();
    const pointerDownOnCell = vi.fn(() => true);
    const session = createTestRendererSession({
      editorSelectionEnd: 5,
      editorSelectionStart: 2,
      isFormulaMode: () => true,
    });
    const interaction = createTestRendererInteraction({
      focusGrid,
      pointerDownOnCell,
    });

    runtime.mount({
      canvasElement,
      rootElement: createTestRootElement({
        height: 160,
        width: 260,
      }),
    });
    bindTestRendererSession(runtime, session, {
      interaction,
    });
    runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout: buildGridLayoutMetrics({
        cols: 4,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 4,
      }),
      rows: 4,
    });

    const pointerDown = createTestCellPointerEvent({
      clientX: chrome.rowHeaderWidth + 1,
      clientY: chrome.columnHeaderHeight + 1,
    });

    canvasElement.dispatch("pointerdown", pointerDown);
    await flushRuntimeMicrotasks();

    expect(pointerDownOnCell).toHaveBeenCalledWith({ row: 0, col: 0 }, false, false);
    expect(pointerDown.stopPropagation).toHaveBeenCalledTimes(1);
    expect(focusGrid).not.toHaveBeenCalled();
    expect(editorTarget.focus).toHaveBeenCalledTimes(1);
    expect(editorTarget.setSelectionRange).toHaveBeenCalledWith(2, 5);
  });

  it("owns header cursor and selection drag through runtime handlers", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getViewportFallbackSize: () => ({
        height: 160,
        width: 260,
      }),
    });
    const rootElement = createTestRootElement({
      height: 160,
      width: 260,
    });
    const focusGrid = vi.fn();
    const selectColumnHeader = vi.fn(() => true);
    const extendColumnHeaderSelection = vi.fn(() => true);
    const session = createTestRendererSession({
      extendColumnHeaderSelection,
      selectColumnHeader,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    runtime.update({
      input: createRendererInput(),
    });

    const header = runtime.createHeaderInteractionHandlers({
      focusGrid,
      openColumnContextMenu: vi.fn(),
      openRowContextMenu: vi.fn(),
    });

    header.onMouseMove(createTestHeaderMouseEvent({
      clientX: chrome.rowHeaderWidth + 100,
      clientY: 8,
    }));
    expect(rootElement.style.cursor).toBe("col-resize");

    header.onMouseLeave();
    expect(rootElement.style.cursor).toBe("");

    bindTestRendererSession(runtime, session);
    runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout: buildGridLayoutMetrics({
        cols: 4,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 4,
      }),
      rows: 4,
    });

    const sessionHeader = runtime.createHeaderInteractionHandlers({
      focusGrid,
      openColumnContextMenu: vi.fn(),
      openRowContextMenu: vi.fn(),
    });

    sessionHeader.onMouseDown(createTestHeaderMouseEvent({
      clientX: chrome.rowHeaderWidth + 50,
      clientY: 8,
      shiftKey: true,
    }));
    expect(selectColumnHeader).toHaveBeenCalledWith(0, 4, true, false);
    expect(focusGrid).toHaveBeenCalledTimes(1);
    expect(rootElement.getFocusCount()).toBe(1);

    sessionHeader.onWindowMouseMove({
      buttons: 1,
      clientX: chrome.rowHeaderWidth + 150,
      clientY: 8,
    });
    expect(extendColumnHeaderSelection).toHaveBeenCalledWith(1, 4);
    expect(focusGrid).toHaveBeenCalledTimes(2);
    expect(rootElement.getFocusCount()).toBe(2);
  });

  it("owns header resize drag preview and publishes it through sheet overlays", async () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getViewportFallbackSize: () => ({
        height: 160,
        width: 260,
      }),
    });
    const rootElement = createTestRootElement({
      height: 160,
      width: 260,
    });
    const setColumnWidth = vi.fn();
    const sheetOverlayModelListener = vi.fn();
    const session = createTestRendererSession({
      selectionState: {
        activeCell: { row: 0, col: 1 },
        ranges: [
          {
            start: { row: 0, col: 1 },
            end: { row: 3, col: 1 },
          },
          {
            start: { row: 0, col: 3 },
            end: { row: 3, col: 3 },
          },
        ],
      },
      setColumnWidth,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement,
    });
    bindTestRendererSession(runtime, session);
    runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout: buildGridLayoutMetrics({
        cols: 4,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 4,
      }),
      rows: 4,
    });
    const unsubscribe = runtime.subscribeSheetOverlayModel(
      sheetOverlayModelListener,
    );

    const header = runtime.createHeaderInteractionHandlers({
      openColumnContextMenu: vi.fn(),
      openRowContextMenu: vi.fn(),
    });
    const startX = chrome.rowHeaderWidth + 200;
    const nextX = startX + 20;

    header.onMouseDown(createTestHeaderMouseEvent({
      clientX: startX,
      clientY: 8,
    }));
    expect(runtime.getResizePreview()).toEqual({
      axis: "column",
      currentClientPos: startX,
      size: 100,
    });
    expect(runtime.getSheetOverlayModel()?.resizePreview).toMatchObject({
      axis: "column",
      badgePosition: {
        left: startX + 8,
        top: 8,
      },
      cursor: "col-resize",
      guideRect: {
        height: 160,
        left: startX,
        top: 0,
        transform: "translateX(-1px)",
        width: 2,
      },
      id: "resize-preview:column",
      kind: "resize-preview",
      label: "100px",
    });
    expect(rootElement.style.cursor).toBe("col-resize");

    runtime.getHeaderResizeDragController().onWindowMouseMove?.({
      clientX: nextX,
      clientY: 8,
      preventDefault: vi.fn(),
    });
    expect(runtime.getResizePreview()).toEqual({
      axis: "column",
      currentClientPos: nextX,
      size: 120,
    });
    expect(runtime.getSheetOverlayModel()?.resizePreview).toMatchObject({
      guideRect: {
        left: nextX,
      },
      label: "120px",
    });

    runtime.getHeaderResizeDragController().onWindowMouseUp?.({
      clientX: nextX,
      clientY: 8,
    });
    expect(runtime.getResizePreview()).toBeNull();
    expect(runtime.getSheetOverlayModel()?.resizePreview).toBeNull();
    expect(rootElement.style.cursor).toBe("");
    expect(setColumnWidth).toHaveBeenNthCalledWith(1, 1, 120);
    expect(setColumnWidth).toHaveBeenNthCalledWith(2, 3, 120);
    await flushRuntimeMicrotasks();
    expect(sheetOverlayModelListener).toHaveBeenCalled();

    unsubscribe();
  });

  it("owns header autofit measurement and commits through session", () => {
    const runtime = createGridRuntime<
      TestRootElement,
      TestCanvasSurface,
      { kind: "overlay" }
    >({
      getResizeMeasurementHost: () => ({
        measureCellText: ({ text, wrapStyle }) => ({
          height: wrapStyle === "wrap" ? 44 : 32,
          width: text.length * 8 + 12,
        }),
      }),
      getViewportFallbackSize: () => ({
        height: 160,
        width: 260,
      }),
    });
    const setColumnWidth = vi.fn();
    const session = createTestRendererSession({
      cells: {
        "0:0": { input: "Long value", value: "Long value" },
      },
      setColumnWidth,
    });

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: createTestRootElement({
        height: 160,
        width: 260,
      }),
    });
    bindTestRendererSession(runtime, session);
    runtime.updateSessionFrame({
      chrome,
      cols: 4,
      layout: buildGridLayoutMetrics({
        cols: 4,
        defaultColumnWidth: 100,
        defaultRowHeight: 24,
        rows: 4,
      }),
      rows: 4,
    });

    const header = runtime.createHeaderInteractionHandlers({
      openColumnContextMenu: vi.fn(),
      openRowContextMenu: vi.fn(),
    });
    header.onDoubleClick(createTestHeaderMouseEvent({
      clientX: chrome.rowHeaderWidth + 100,
      clientY: 8,
    }));

    expect(setColumnWidth).toHaveBeenCalledWith(0, 92);
  });

  it("clears handles on dispose and rejects further updates", () => {
    const runtime = createGridRuntime();

    runtime.mount({
      canvasElement: createTestCanvasSurface(),
      rootElement: {},
    });
    runtime.dispose();

    expect(runtime.getSnapshot()).toEqual({
      canvasElement: null,
      overlayHostElement: null,
      rendererModel: null,
      rootElement: null,
      status: "disposed",
    });
    expect(() => runtime.update({
      getGrid: () => null,
      input: createRendererInput(),
    })).toThrow("Cannot use a disposed grid runtime");
  });
});

interface TestCanvasSurface extends GridCanvasSurface {
  addEventListener: (
    type: TestCanvasEventType,
    listener: TestCanvasEventListener,
  ) => void;
  dispatch: (type: TestCanvasEventType, event: unknown) => void;
  kind: "canvas";
  removeEventListener: (
    type: TestCanvasEventType,
    listener: TestCanvasEventListener,
  ) => void;
  style: {
    cursor: string;
  };
}

interface TestEventTarget {
  addEventListener: (
    type: string,
    listener: TestEventListener,
  ) => void;
  dispatch: (type: string, event?: unknown) => void;
  removeEventListener: (
    type: string,
    listener: TestEventListener,
  ) => void;
}

interface TestRootElement extends TestEventTarget {
  focus: () => void;
  getBoundingClientRect: () => {
    height: number;
    left: number;
    top: number;
    width: number;
  };
  getFocusCount: () => number;
  kind: "root";
  setSize: (size: { height: number; width: number }) => void;
  style: {
    cursor: string;
  };
}

type TestEventListener = (event: unknown) => void;
type TestCanvasEventListener = (event: unknown) => void;
type TestCanvasEventType =
  | "contextmenu"
  | "dblclick"
  | "pointerdown"
  | "pointerleave"
  | "pointermove";
type TestKeyboardEvent = {
  altKey?: boolean;
  blocked?: boolean;
  code?: string;
  ctrlKey?: boolean;
  key?: string;
  kind: "keyboard";
  metaKey?: boolean;
  preventDefault?: () => void;
  shiftKey?: boolean;
};
type TestClipboardEvent = {
  blocked?: boolean;
  clipboardData?: {
    getData: (type: string) => string;
    setData: (type: string, data: string) => void;
  };
  kind: "clipboard";
  preventDefault?: () => void;
};
type TestMouseEvent = { kind: "mouse-event" };
type TestPointerEvent = { kind: "pointer-event" };
type TestRootMouseEvent = {
  blocked?: boolean;
  cancelBubble?: boolean;
  kind: "root-mouse";
};
type TestRootScrollEvent = { blocked?: boolean; kind: "root-scroll" };
type TestWindowMouseEvent = {
  clientX?: number;
  clientY?: number;
  kind: "window-mouse";
};
type TestWindowPointerEvent = {
  clientX?: number;
  clientY?: number;
  kind: "window-pointer";
  pointerId?: number;
};

function createTestCanvasSurface(): TestCanvasSurface {
  const target = createTestEventTarget();

  return {
    addEventListener: target.addEventListener,
    dispatch: target.dispatch,
    height: 0,
    kind: "canvas",
    removeEventListener: target.removeEventListener,
    style: {
      cursor: "",
    },
    width: 0,
    getContext: () => null,
  };
}

function createTestEventTarget(): TestEventTarget {
  const listeners = new Map<string, Set<TestEventListener>>();

  return {
    addEventListener: (type, listener) => {
      const eventListeners = listeners.get(type) ?? new Set();
      eventListeners.add(listener);
      listeners.set(type, eventListeners);
    },
    dispatch: (type, event) => {
      for (const listener of listeners.get(type) ?? []) {
        listener(event);
      }
    },
    removeEventListener: (type, listener) => {
      listeners.get(type)?.delete(listener);
    },
  };
}

function createTestRootElement(
  initialSize: { height: number; width: number } = {
    height: 0,
    width: 0,
  },
): TestRootElement {
  let size = initialSize;
  let focusCount = 0;
  return {
    ...createTestEventTarget(),
    focus: () => {
      focusCount += 1;
    },
    getBoundingClientRect: () => ({
      left: 0,
      top: 0,
      ...size,
    }),
    getFocusCount: () => focusCount,
    kind: "root",
    setSize: (nextSize) => {
      size = nextSize;
    },
    style: {
      cursor: "",
    },
  };
}

function createTestBodyOverlayPointerEvent(
  overrides: Partial<{
    button: number;
    buttons: number;
    clientX: number;
    clientY: number;
    isPrimary: boolean;
    pointerType: string;
    preventDefault: () => void;
    stopPropagation: () => void;
  }> = {},
) {
  return {
    button: 0,
    buttons: 0,
    clientX: 0,
    clientY: 0,
    isPrimary: true,
    pointerType: "mouse",
    preventDefault: () => undefined,
    stopPropagation: () => undefined,
    ...overrides,
  };
}

function createTestBodyMouseEvent(
  overrides: Partial<{
    clientX: number;
    clientY: number;
    preventDefault: () => void;
  }> = {},
) {
  return {
    clientX: 0,
    clientY: 0,
    preventDefault: vi.fn(),
    ...overrides,
  };
}

function createTestClipboardEvent(
  readData: Record<string, string> = {},
): TestClipboardEvent & {
  getWrittenData: () => Record<string, string>;
  preventDefault: ReturnType<typeof vi.fn>;
} {
  const writtenData: Record<string, string> = {};
  const preventDefault = vi.fn();

  return {
    clipboardData: {
      getData: (type) => readData[type] ?? "",
      setData: (type, data) => {
        writtenData[type] = data;
      },
    },
    getWrittenData: () => writtenData,
    kind: "clipboard",
    preventDefault,
  };
}

function createTestHeaderMouseEvent(
  overrides: Partial<{
    button: number;
    clientX: number;
    clientY: number;
    ctrlKey: boolean;
    metaKey: boolean;
    preventDefault: () => void;
    shiftKey: boolean;
    stopPropagation: () => void;
  }> = {},
) {
  return {
    button: 0,
    clientX: 0,
    clientY: 0,
    ctrlKey: false,
    metaKey: false,
    preventDefault: vi.fn(),
    shiftKey: false,
    stopPropagation: vi.fn(),
    ...overrides,
  };
}

function createTestPointerCaptureTarget() {
  const capturedPointerIds = new Set<number>();

  return {
    hasPointerCapture: vi.fn((pointerId: number) =>
      capturedPointerIds.has(pointerId),
    ),
    releasePointerCapture: vi.fn((pointerId: number) => {
      capturedPointerIds.delete(pointerId);
    }),
    setPointerCapture: vi.fn((pointerId: number) => {
      capturedPointerIds.add(pointerId);
    }),
  };
}

function createTestCellPointerEvent(
  overrides: Partial<{
    button: number;
    clientX: number;
    clientY: number;
    ctrlKey: boolean;
    currentTarget: ReturnType<typeof createTestPointerCaptureTarget>;
    isPrimary: boolean;
    metaKey: boolean;
    pointerId: number;
    pointerType: string;
    preventDefault: () => void;
    shiftKey: boolean;
    stopPropagation: () => void;
  }> = {},
) {
  return {
    button: 0,
    clientX: 0,
    clientY: 0,
    ctrlKey: false,
    currentTarget: createTestPointerCaptureTarget(),
    isPrimary: true,
    metaKey: false,
    pointerId: 1,
    pointerType: "mouse",
    preventDefault: vi.fn(),
    shiftKey: false,
    stopPropagation: vi.fn(),
    ...overrides,
  };
}

function createTestTableSelectionPointerEvent(
  overrides: Partial<{
    button: number;
    buttons: number;
    clientX: number;
    clientY: number;
    ctrlKey: boolean;
    detail: number;
    isPrimary: boolean;
    metaKey: boolean;
    pointerType: string;
    preventDefault: () => void;
  }> = {},
) {
  return {
    button: 0,
    buttons: 0,
    clientX: 0,
    clientY: 0,
    ctrlKey: false,
    detail: 1,
    isPrimary: true,
    metaKey: false,
    pointerType: "mouse",
    preventDefault: vi.fn(),
    ...overrides,
  };
}

function createTestRootInteractionSystem({
  rootMouseEvents = [],
  surfaceCursor,
  surfacePointerEvents = [],
}: {
  rootMouseEvents?: TestRootMouseEvent[];
  surfaceCursor: string | null;
  surfacePointerEvents?: TestPointerEvent[];
}): GridRuntimeRootInteractionSystem<
  TestRootMouseEvent,
  TestWindowMouseEvent,
  TestKeyboardEvent,
  TestPointerEvent,
  TestMouseEvent,
  TestWindowPointerEvent
> {
  return {
    header: {
      onContextMenu: (event) => {
        rootMouseEvents.push(event);
      },
      onDoubleClick: (event) => {
        rootMouseEvents.push(event);
      },
      onMouseDown: (event) => {
        rootMouseEvents.push(event);
      },
      onMouseLeave: () => undefined,
      onMouseMove: (event) => {
        rootMouseEvents.push(event);
      },
      onWindowBlur: () => undefined,
      onWindowMouseMove: () => undefined,
      onWindowMouseUp: () => undefined,
    },
    surface: {
      onContextMenu: () => undefined,
      onDoubleClick: () => undefined,
      onPointerDown: (event) => {
        surfacePointerEvents.push(event);
      },
      onPointerLeave: () => undefined,
      onPointerMove: (event) => {
        surfacePointerEvents.push(event);
      },
      onWindowBlur: () => undefined,
      onWindowPointerCancel: () => undefined,
      onWindowPointerMove: () => undefined,
      onWindowPointerUp: () => undefined,
      surfaceCursor,
    },
    windowDragControllers: {},
  };
}

function createTestRootScrollController({
  scrollEvents,
}: {
  scrollEvents: { scrollLeft: number; scrollTop: number }[];
}) {
  return {
    onScroll: (scroll: { scrollLeft: number; scrollTop: number }) => {
      scrollEvents.push(scroll);
    },
  };
}

function createTestVirtualScrollController({
  nextScroll,
}: {
  nextScroll: { scrollLeft: number; scrollTop: number };
}): GridRootVirtualScrollController {
  const currentScroll = {
    scrollLeft: 0,
    scrollTop: 0,
  };

  return {
    getCurrentScroll: () => currentScroll,
    getScrollbarModel: () => ({
      corner: null,
      horizontal: null,
      thickness: 12,
      vertical: null,
    }),
    resolveScrollbarThumbDragCommand: () => ({
      type: "none",
    }),
    resolveScrollIntoViewCommand: () => ({
      type: "none",
    }),
    resolveScrollToCommand: () => ({
      type: "none",
    }),
    resolveWheelScrollCommand: () => ({
      scroll: nextScroll,
      type: "apply-scroll",
    }),
  };
}

function createTestSurfaceController<
  TWindowPointerEvent = TestPointerEvent,
>({
  mouseEvents = [],
  pointerEvents = [],
  surfaceCursor,
}: {
  mouseEvents?: TestMouseEvent[];
  pointerEvents?: TestPointerEvent[];
  surfaceCursor: string | null;
}): GridRuntimeSurfaceController<
  TestPointerEvent,
  TestMouseEvent,
  TWindowPointerEvent
> {
  return {
    onContextMenu: (event) => {
      mouseEvents.push(event);
    },
    onDoubleClick: (event) => {
      mouseEvents.push(event);
    },
    onPointerDown: (event) => {
      pointerEvents.push(event);
    },
    onPointerLeave: (event) => {
      pointerEvents.push(event);
    },
    onPointerMove: (event) => {
      pointerEvents.push(event);
    },
    onWindowPointerCancel: () => undefined,
    onWindowPointerMove: () => undefined,
    onWindowPointerUp: () => undefined,
    surfaceCursor,
  };
}

function createTestRootInteractionController({
  keyboardEvents = [],
  rootMouseEvents = [],
  windowBlur = () => undefined,
  windowMouseEvents = [],
  windowPointerEvents = [],
}: {
  keyboardEvents?: TestKeyboardEvent[];
  rootMouseEvents?: TestRootMouseEvent[];
  windowBlur?: () => void;
  windowMouseEvents?: TestWindowMouseEvent[];
  windowPointerEvents?: TestWindowPointerEvent[];
}): GridRuntimeRootInteractionController<
  TestRootMouseEvent,
  TestWindowMouseEvent,
  TestKeyboardEvent,
  TestPointerEvent,
  TestMouseEvent,
  TestWindowPointerEvent
> {
  return {
    onContextMenu: (event) => {
      rootMouseEvents.push(event);
    },
    onDoubleClick: (event) => {
      rootMouseEvents.push(event);
    },
    onMouseDown: (event) => {
      rootMouseEvents.push(event);
    },
    onMouseLeave: (event) => {
      rootMouseEvents.push(event);
    },
    onMouseMove: (event) => {
      rootMouseEvents.push(event);
    },
    onWindowBlur: windowBlur,
    onWindowKeyDown: (event) => {
      keyboardEvents.push(event);
    },
    onWindowMouseMove: (event) => {
      windowMouseEvents.push(event);
    },
    onWindowMouseUp: (event) => {
      windowMouseEvents.push(event);
    },
    surface: {
      onContextMenu: () => undefined,
      onDoubleClick: () => undefined,
      onPointerDown: () => undefined,
      onPointerLeave: () => undefined,
      onPointerMove: () => undefined,
      onWindowPointerCancel: (event) => {
        windowPointerEvents.push(event);
      },
      onWindowPointerMove: (event) => {
        windowPointerEvents.push(event);
      },
      onWindowPointerUp: (event) => {
        windowPointerEvents.push(event);
      },
    },
  };
}

function createTestScrollInteractionController({
  pointerEvents = [],
  wheelEvents = [],
}: {
  pointerEvents?: TestRootScrollEvent[];
  wheelEvents?: TestRootScrollEvent[];
}): GridRuntimeScrollInteractionController {
  return {
    onPointerDownCapture: (event) => {
      pointerEvents.push(event as unknown as TestRootScrollEvent);
    },
    onWheel: (event) => {
      wheelEvents.push(event as unknown as TestRootScrollEvent);
    },
    onWindowPointerCancel: (event) => {
      pointerEvents.push(event as unknown as TestRootScrollEvent);
    },
    onWindowPointerMove: (event) => {
      pointerEvents.push(event as unknown as TestRootScrollEvent);
    },
    onWindowPointerUp: (event) => {
      pointerEvents.push(event as unknown as TestRootScrollEvent);
    },
  };
}

function createTestKeyboardClipboardController({
  clipboardEvents = [],
  keyboardEvents = [],
}: {
  clipboardEvents?: TestClipboardEvent[];
  keyboardEvents?: TestKeyboardEvent[];
}): GridRuntimeKeyboardClipboardController<
  TestKeyboardEvent,
  TestClipboardEvent
> {
  return {
    onCopy: (event) => {
      clipboardEvents.push(event);
    },
    onCut: (event) => {
      clipboardEvents.push(event);
    },
    onKeyDown: (event) => {
      keyboardEvents.push(event);
    },
    onPaste: (event) => {
      clipboardEvents.push(event);
    },
  };
}

function createRendererInput({
  tables = [],
}: {
  tables?: SpreadsheetTable[];
} = {}) {
  const layout = buildGridLayoutMetrics({
    cols: 4,
    defaultColumnWidth: 100,
    defaultRowHeight: 24,
    rows: 4,
  });
  const renderTransaction = buildGridRenderTransaction({
    chrome,
    layout,
    viewport: {
      height: 160,
      scrollLeft: 0,
      scrollTop: 0,
      width: 260,
    },
  });

  return createGridRendererInput({
    borderOverlayKeys: {
      borderEdgesKey: "{}",
      filteredRowsKey: "{}",
      hiddenColumnsKey: "{}",
      hiddenRowsKey: "{}",
      mergesKey: "{}",
    },
    cells: {
      cellSource: emptyRendererCellSource,
    },
    clipboard: {
      activeSheetId: "sheet-1",
      clipboard: null,
      clipboardMode: null,
      showClipboardOverlay: false,
    },
    fill: {
      editingCell: null,
      selection,
      spillAnchor: null,
    },
    fillPreview: null,
    freeze: renderTransaction.freeze,
    gridWindow: {
      renderTransaction,
      visibleWindow: renderTransaction.cellPanes[0]!.window,
    },
    headers: {
      ranges: selection.ranges,
    },
    layout,
    referenceHighlights: {
      activeSheetName: "Sheet1",
      editingSheetName: "Sheet1",
      formulaRefs: [],
    },
    tables: {
      activeCell: selection.activeCell,
      activeSheetId: "sheet-1",
      editingCell: null,
      tables,
    },
    tableResizePreview: null,
  });
}

function createTestTable(): SpreadsheetTable {
  return {
    id: "table-1",
    name: "Table1",
    sheetId: "sheet-1",
    range: {
      start: { row: 0, col: 0 },
      end: { row: 3, col: 2 },
    },
    hasHeaders: true,
    columns: [
      { id: "col-1", index: 0, name: "A" },
      { id: "col-2", index: 1, name: "B" },
      { id: "col-3", index: 2, name: "C" },
    ],
  };
}

function createTestRendererSession({
  autofillSelectionTo = () => undefined,
  cells = {},
  copy = () => undefined,
  copySelectionAsTSV = () => "",
  cut = () => undefined,
  doubleClickCell = () => true,
  editorSelectionEnd = 0,
  editorSelectionStart = 0,
  editingCell = null,
  extendColumnHeaderSelection = () => true,
  extendRowHeaderSelection = () => true,
  getAutofillPlan = () => null,
  getFocusCell = () => selectionState.activeCell,
  getActiveSheetId = () => "sheet-1",
  getClipboardMimeType = () => "application/x-msheet-test",
  getClipboardPayload = () => null,
  gridSize = { cols: 4, rows: 4 },
  isFormulaMode = () => false,
  paste = () => ({ ok: true }),
  pasteClipboardPayload = () => ({ ok: true }),
  pasteText = () => ({ ok: true }),
  prepareBodyContextMenuSelection = () => true,
  prepareColumnHeaderContextMenuSelection = () => true,
  prepareRowHeaderContextMenuSelection = () => true,
  resizeTable = () => null,
  selectAllHeaders = () => true,
  selectColumnHeader = () => true,
  selectRowHeader = () => true,
  selectTableRange = () => true,
  selectionState = selection,
  setColumnWidth = () => undefined,
  setRowHeight = () => undefined,
  sheets = {
    "sheet-1": createTestSheet("sheet-1", "Sheet1"),
  },
  tables = {},
}: {
  autofillSelectionTo?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["selection"]["autofillTo"];
  cells?: Record<string, CellData>;
  copy?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["clipboard"]["copy"];
  copySelectionAsTSV?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["clipboard"]["copySelectionAsTSV"];
  cut?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["clipboard"]["cut"];
  doubleClickCell?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["editor"]["doubleClickCell"];
  editorSelectionEnd?: number;
  editorSelectionStart?: number;
  editingCell?: CellCoord | null;
  extendColumnHeaderSelection?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["selection"]["extendColumnHeaderSelection"];
  extendRowHeaderSelection?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["selection"]["extendRowHeaderSelection"];
  getAutofillPlan?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["selection"]["getAutofillPlan"];
  getFocusCell?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["selection"]["getFocusCell"];
  getActiveSheetId?: () => string;
  getClipboardMimeType?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["clipboard"]["getMimeType"];
  getClipboardPayload?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["clipboard"]["getPayload"];
  gridSize?: { cols: number; rows: number };
  isFormulaMode?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["editor"]["isFormulaMode"];
  paste?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["clipboard"]["paste"];
  pasteClipboardPayload?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["clipboard"]["pastePayload"];
  pasteText?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["clipboard"]["pasteText"];
  prepareBodyContextMenuSelection?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["selection"]["prepareBodyContextMenuSelection"];
  prepareColumnHeaderContextMenuSelection?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["selection"]["prepareColumnHeaderContextMenuSelection"];
  prepareRowHeaderContextMenuSelection?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["selection"]["prepareRowHeaderContextMenuSelection"];
  resizeTable?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["tables"]["resize"];
  selectAllHeaders?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["selection"]["selectAllHeaders"];
  selectColumnHeader?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["selection"]["selectColumnHeader"];
  selectRowHeader?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["selection"]["selectRowHeader"];
  selectTableRange?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["selection"]["selectTableRange"];
  selectionState?: SelectionState;
  setColumnWidth?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["structural"]["setColumnWidth"];
  setRowHeight?: GridRendererSessionWithCells<
    CanvasCellSourceReadModel,
    null
  >["structural"]["setRowHeight"];
  sheets?: Record<string, Worksheet>;
  tables?: Record<string, SpreadsheetTable>;
  } = {}): GridRendererSessionWithCells<CanvasCellSourceReadModel, null> {
  return {
    clipboard: {
      copy,
      copySelectionAsTSV,
      cut,
      getMimeType: getClipboardMimeType,
      getPayload: getClipboardPayload,
      paste,
      pastePayload: pasteClipboardPayload,
      pasteText,
    },
    editor: {
      doubleClickCell,
      getFormulaArgumentSeparator: () => ",",
      getFormulaAssistState: () => ({
        autocompleteIndex: -1,
        signatureOptionIndex: -1,
      }),
      getFormulaAutocompleteResult: () => null,
      getFormulaRefs: () => [],
      getFormulaRefTextSegments: () => [],
      getFormulaSignatureHelpResult: () => null,
      isFormulaMode,
      resolveFormulaSignatureOptionIndex: () => null,
    },
    filters: {
      clearActiveHeaderMenuSource: () => undefined,
      dispatchHeaderMenuCommand: () => true,
      getActiveHeaderMenuSource: () => null,
      getHeaderModels: () => [],
      getTargetHeaderMenuModel: () => null,
      setActiveHeaderMenuSource: () => undefined,
    },
    grid: {
      getActiveReferenceHighlights: () => [],
      createCellDisplayResolver: () => (cell) => ({
        text: cell?.input ?? "",
      }),
      createCellReadContext: () => null,
      getCellDisplayTextAlign: () => "left",
      getCellDisplayTextColor: (cell, display) =>
        display?.color ?? cell?.format?.textColor ?? "",
      getDisplaySettings: () => ({
        dateOrderPreference: "browser",
        decimalSeparator: ".",
        functionLanguage: "en",
        locale: "en-US",
        thousandsSeparator: ",",
      }),
      getDocumentState: () => ({
        sheets,
        tables,
      }),
      getDocumentRevision: () => 0,
      getCellReadModel: (row, col) => ({
        bounds: createBounds(row, col, row, col),
        cell: cells[`${row}:${col}`],
        isActive:
          selectionState.activeCell.row === row
          && selectionState.activeCell.col === col,
        isEditing: editingCell?.row === row && editingCell.col === col,
        isSelected: false,
      }),
      getCellReadModels(bounds) {
        const models = [];
        for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
          for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
            models.push(this.getCellReadModel(row, col));
          }
        }
        return models;
      },
      getGridSize: () => gridSize,
      getStoredCellData: (row, col) => cells[`${row}:${col}`],
    },
    getState: () => ({
      activeSheetId: getActiveSheetId(),
      clipboard: null,
      clipboardMode: null,
      clipboardOverlayVisible: false,
      editorSelectionEnd,
      editorSelectionStart,
      editingCell,
      editingSheetId: null,
      selection: selectionState,
    }),
    selection: {
      autofillTo: autofillSelectionTo,
      extendColumnHeaderSelection,
      extendRowHeaderSelection,
      getAutofillPlan,
      getFocusCell,
      prepareBodyContextMenuSelection,
      prepareColumnHeaderContextMenuSelection,
      prepareRowHeaderContextMenuSelection,
      selectAllHeaders,
      selectColumnHeader,
      selectRowHeader,
      selectTableRange,
    },
    structural: {
      setColumnWidth,
      setRowHeight,
    },
    tables: {
      createSetColumnTotalCommand: (tableId, columnIndex, totalFunction) => ({
        columnIndex,
        kind: "setTableColumnTotal",
        tableId,
        totalFunction,
      }),
      dispatchTotalRowCommand: () => true,
      resize: resizeTable,
    },
  };
}

function createTestRendererInteraction({
  focusEditor = () => undefined,
  focusGrid = () => undefined,
  handleGridKey = () => false,
  pointerDownOnCell = () => true,
  pointerMoveToCell = () => undefined,
  pointerUp = () => undefined,
}: Partial<GridRendererInteractionSession> = {}): GridRendererInteractionSession {
  return {
    focusEditor,
    focusGrid,
    handleGridKey,
    pointerDownOnCell,
    pointerMoveToCell,
    pointerUp,
  };
}

function createTestRendererInvalidation(): GridRendererInvalidationSource {
  return {
    subscribeRendererInvalidation: () => () => undefined,
  };
}

function bindTestRendererSession(
  runtime: {
    bindSessionRuntime: (
      input: GridRuntimeSessionBinding<
        CanvasCellSourceReadModel,
        null,
        unknown,
        unknown
      >,
    ) => void;
  },
  session: GridRendererSessionWithCells<CanvasCellSourceReadModel, null>,
  {
    interaction = createTestRendererInteraction(),
    invalidation = createTestRendererInvalidation(),
  }: {
    interaction?: GridRendererInteractionSession;
    invalidation?: GridRendererInvalidationSource;
  } = {},
): void {
  runtime.bindSessionRuntime({
    interaction,
    invalidation,
    session,
  });
}

function createTestSheet(id: string, name: string): Worksheet {
  return {
    id,
    name,
    borderEdges: {},
    cells: {},
    columnWidths: {},
    conditionalFormats: [],
    filteredRows: {},
    hiddenColumns: {},
    hiddenRows: {},
    merges: {},
    rowHeights: {},
  };
}

function flushRuntimeMicrotasks(): Promise<void> {
  return new Promise((resolve) => {
    const host = globalThis as {
      queueMicrotask?: (callback: () => void) => void;
    };
    if (typeof host.queueMicrotask === "function") {
      host.queueMicrotask(resolve);
      return;
    }

    Promise.resolve().then(resolve);
  });
}

function createBounds(
  top: number,
  left: number,
  bottom: number,
  right: number,
): RectBounds {
  return {
    topLeft: { row: top, col: left },
    bottomRight: { row: bottom, col: right },
  };
}
