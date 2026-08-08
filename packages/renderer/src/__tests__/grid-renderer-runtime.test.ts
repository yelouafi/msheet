import { describe, expect, it, vi } from "vitest";
import type { RectBounds } from "@msheet/core/bounds";
import type { SelectionState } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import type { GridRootInteractionControllers } from "../grid-root-interaction-system";
import { createGridRendererInput } from "../grid-renderer-input";
import type { GridRendererCellSource } from "../grid-renderer-input";
import {
  createGridRendererRuntimeModel,
  createGridRendererRuntimeRootInteractionModel,
  createGridRendererRuntimeSurfaceInteractionModel,
} from "../grid-renderer-runtime";
import type { GridSurfaceInteractionResolver } from "../grid-surface-interaction-resolver";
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

describe("grid renderer runtime", () => {
  it("creates the post-input render and interaction model bundle", () => {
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
    const visibleWindow = renderTransaction.cellPanes[0]!.window;
    const rendererInput = createGridRendererInput({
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
        visibleWindow,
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
      sheetOverlays: {
        dataValidationDropdown: {
          readModel: {
            activeCell: { row: 0, col: 0 },
            currentValue: "",
            options: [{
              command: {
                kind: "selectListValue",
                sheetId: "sheet-1",
                coord: { row: 0, col: 0 },
                value: "North",
              },
              label: "North",
              selected: false,
              value: "North",
            }],
            ruleId: "dv-1",
            sheetId: "sheet-1",
          },
        },
        filterHeader: {
          activeMenuSource: {
            col: 1,
            target: {
              kind: "range",
              sheetId: "sheet-1",
            },
          },
          headers: [{
            bounds: {
              topLeft: { row: 0, col: 0 },
              bottomRight: { row: 5, col: 2 },
            },
            columns: [{
              col: 1,
              filtered: true,
              headerLabel: "Status",
              sorted: false,
            }],
            target: {
              kind: "range",
              sheetId: "sheet-1",
            },
          }],
        },
        tableTotalRow: {},
      },
      tables: {
        activeCell: selection.activeCell,
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [],
      },
      tableResizePreview: null,
    });
    const grid = {
      getBoundingClientRect: () => ({
        left: 10,
        top: 20,
      }),
      scrollLeft: 0,
      scrollTop: 0,
    };
    const runtime = createGridRendererRuntimeModel({
      contextMenu: {
        session: {
          gridContextMenu: {
            getModel: (kind: "cell") => ({
              id: `context-menu:${kind}`,
              kind,
            }),
          },
        },
        state: {
          kind: "cell" as const,
          x: 280,
          y: 170,
        },
      },
      getGrid: () => grid,
      input: rendererInput,
      paintCacheKey: "font-v1",
    });

    expect(runtime.contextMenu).toEqual({
      anchorPoint: {
        x: 280,
        y: 170,
      },
      id: "grid-context-menu:cell",
      kind: "grid-context-menu",
      model: {
        id: "context-menu:cell",
        kind: "cell",
      },
      state: {
        kind: "cell",
        x: 280,
        y: 170,
      },
    });
    expect(runtime.frameModels.frameModel).toBe(runtime.frameModel);
    expect(runtime.frameModels.interactionFrameModel).toBe(
      runtime.interactionFrameModel,
    );
    expect(runtime.frameModel.renderTransaction).toBe(renderTransaction);
    expect(runtime.gridRootHostModel.root.testId).toBe("grid-root");
    expect(runtime.gridRootHostModel.interactionLayer.style.width).toBe(
      `${layout.width}px`,
    );
    expect(runtime.viewportCanvasModel.frameModel).toBe(runtime.frameModel);
    expect(runtime.viewportCanvasModel.paintCacheKey).toBe("font-v1");
    expect(runtime.sheetOverlayModel.filterHeader.buttons[0]).toMatchObject({
      col: 1,
      filtered: true,
      headerLabel: "Status",
      id: "filter-header-button:range:sheet-1:1",
      target: {
        kind: "range",
        sheetId: "sheet-1",
      },
      targetKey: "range:sheet-1",
    });
    expect(runtime.sheetOverlayModel.filterHeader.activeMenuAnchor?.button).toBe(
      runtime.sheetOverlayModel.filterHeader.buttons[0],
    );
    expect(runtime.sheetOverlayModel.dataValidationDropdown).toMatchObject({
      activeCell: { row: 0, col: 0 },
      options: [{ label: "North", value: "North" }],
      ruleId: "dv-1",
      sheetId: "sheet-1",
    });
    expect(runtime.surfaceResolverModel.getCellFromPoint(
      10 + chrome.rowHeaderWidth + 12,
      20 + chrome.columnHeaderHeight + 10,
    )).toEqual({ row: 0, col: 0 });
    expect(
      runtime.surfaceResolverModel.interactionResolver.getColumnHeaderFromPoint(
        10 + chrome.rowHeaderWidth + 12,
      ),
    ).toBe(0);
  });

  it("creates surface interaction and root interaction models", () => {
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
    const rendererInput = createGridRendererInput({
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
        tables: [],
      },
      tableResizePreview: null,
    });
    const getCellFromPoint = vi.fn();
    const interactionResolver = {} as GridSurfaceInteractionResolver;
    const startFillDrag = vi.fn(() => true);
    const startTableResizeDrag = vi.fn(() => false);

    const surfaceModel = createGridRendererRuntimeSurfaceInteractionModel({
      cols: 10,
      getCellFromPoint,
      interactionResolver,
      rows: 20,
      selection: rendererInput.overlays.fill.selection,
      startFillDrag,
      startTableResizeDrag,
    });

    expect(surfaceModel.surfaceInteraction).toMatchObject({
      cols: 10,
      getCellFromPoint,
      interactionResolver,
      rows: 20,
      selection,
      startFillDrag,
      startTableResizeDrag,
    });

    const controllers = {
      header: { onMouseDown: vi.fn() },
      surface: { onPointerDown: vi.fn(), surfaceCursor: "cell" },
    } as unknown as GridRootInteractionControllers<
      { kind: "mouse" },
      { kind: "mouse" },
      { kind: "pointer" },
      { kind: "mouse" },
      { kind: "pointer" }
    >;
    const autofillDragController = { onWindowMouseMove: vi.fn() };
    const resizeDragController = { onWindowMouseUp: vi.fn() };
    const tableResizeDragController = { onWindowBlur: vi.fn() };

    const rootModel = createGridRendererRuntimeRootInteractionModel({
      autofillDragController,
      interactionControllers: controllers,
      resizeDragController,
      tableResizeDragController,
    });

    expect(rootModel.rootInteractionSystem.header).toBe(controllers.header);
    expect(rootModel.rootInteractionSystem.surface).toBe(controllers.surface);
    expect(rootModel.rootInteractionSystem.windowDragControllers).toEqual({
      autofill: autofillDragController,
      resize: resizeDragController,
      tableResize: tableResizeDragController,
    });
  });
});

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
