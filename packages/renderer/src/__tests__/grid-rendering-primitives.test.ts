import { buildGridRenderTransaction, getSheetOverlayRenderGeometry } from "../transaction";
import { getSheetPointFromGridPoint } from "../grid-hit-testing";
import { createSheetOverlayButtonModel, getOverlayPaneStickyAxes } from "../overlay-commands";
import { parseBorderOverlayState, createBorderOverlayCommands } from "../border-overlay";
import { getCanvasCellWrapStyle } from "../sheet-canvas-cell-style";
import { createCanvasCellModelSource, createCanvasCellSourceProvider } from "../sheet-canvas-cell-model";
import { getCanvasOverflowTextClipRect, getCanvasOverflowTextClipRectForReader } from "../sheet-canvas-overflow-clip";
import { createGridInteractionFrameModel } from "../grid-interaction-hit-testing";
import { createGridFrameSnapshot } from "../grid-frame-snapshot";
import { createGridRootHostModel } from "../grid-root-host";
import { createGridRootScrollContentSize, createGridRootScrollModel } from "../grid-root-scroll-model";
import { createGridRootScrollbarModel } from "../grid-root-scrollbar-model";
import { createGridRootScrollIntoViewController } from "../grid-root-scroll-into-view-controller";
import { createGridRootWheelScrollController } from "../grid-root-wheel-scroll-controller";
import { createGridFrameModel } from "../grid-frame-model";
import { createGridViewportCanvasModel, createGridViewportCanvasSurfaceController, paintGridViewportCanvasModel, paintGridViewportFrame } from "../grid-viewport-canvas";
import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";

describe("grid rendering primitives", () => {
  it("keeps shared render transactions, geometry and canvas primitives consistent", () => {
    const layout = buildGridLayoutMetrics({
      cols: 5,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 5,
    });
    const renderTransaction = buildGridRenderTransaction({
      chrome: {
        columnHeaderHeight: 24,
        rowHeaderWidth: 50,
      },
      layout,
      viewport: {
        height: 180,
        scrollLeft: 30,
        scrollTop: 48,
        width: 320,
      },
    });

    expect(renderTransaction.cellPanes.map((pane) => pane.id)).toEqual(["body"]);
    expect(getSheetPointFromGridPoint({
      point: { x: 70, y: 36 },
      renderTransaction,
    })).toEqual({ x: 50, y: 60 });
    expect(getSheetOverlayRenderGeometry(
      renderTransaction,
      { height: 24, left: 100, top: 48, width: 100 },
    )).toMatchObject({
      paneId: "body",
      stickyX: false,
      stickyY: false,
    });
    const buttonModel = createSheetOverlayButtonModel({
      anchorRect: { height: 24, left: 100, top: 48, width: 100 },
      buttonHeight: 16,
      buttonWidth: 16,
      renderTransaction,
    });
    expect(buttonModel).toMatchObject({
      buttonRect: {
        height: 16,
        width: 16,
      },
      stickyX: false,
      stickyY: false,
    });
    expect(getOverlayPaneStickyAxes(buttonModel!)).toEqual({
      stickyX: false,
      stickyY: false,
    });
    const borderState = parseBorderOverlayState({
      borderEdgesKey: "{}",
      filteredRowsKey: "{}",
      hiddenColumnsKey: "{}",
      hiddenRowsKey: "{}",
      mergesKey: "{}",
    });
    expect(createBorderOverlayCommands({
      layout,
      renderTransaction,
      state: borderState,
    })).toEqual([]);
    expect(getCanvasCellWrapStyle(undefined)).toBe("overflow");
    expect(createCanvasCellModelSource({
      bounds: {
        bottomRight: { row: 0, col: 0 },
        topLeft: { row: 0, col: 0 },
      },
      cell: undefined,
      displayText: "A",
      isActive: false,
      isEditing: false,
      isSelected: false,
      rect: { height: 24, left: 0, top: 0, width: 100 },
      textAlign: "left",
      textClipRect: { left: 0, width: 100 },
      textColorOverride: null,
    })).toMatchObject({
      displayText: "A",
      wrapStyle: "overflow",
    });
    const sourceProvider = createCanvasCellSourceProvider({
      layout,
      reader: {
        createReadContext: () => ({ snapshot: "test" }),
        getCellReadModel: () => ({
          bounds: {
            bottomRight: { row: 0, col: 0 },
            topLeft: { row: 0, col: 0 },
          },
          cell: undefined,
          isActive: false,
          isEditing: false,
          isSelected: false,
        }),
        getCellReadModels: () => [{
          bounds: {
            bottomRight: { row: 0, col: 0 },
            topLeft: { row: 0, col: 0 },
          },
          cell: undefined,
          isActive: false,
          isEditing: false,
          isSelected: false,
        }],
      },
      resolveDisplayText: () => "provider",
      resolveTextAlign: () => "left",
      resolveTextClipRect: ({ rect }) => ({ left: rect.left, width: rect.width }),
      resolveTextColorOverride: () => null,
    });
    const sourceReadModels = sourceProvider.getReadModels({
      bottomRight: { row: 0, col: 0 },
      topLeft: { row: 0, col: 0 },
    });
    expect(sourceReadModels).toHaveLength(1);
    expect(sourceProvider.createSource(sourceReadModels[0]!, {
      height: 24,
      left: 0,
      top: 0,
      width: 100,
    })).toMatchObject({
      displayText: "provider",
      rect: { height: 24, left: 0, top: 0, width: 100 },
    });
    expect(getCanvasOverflowTextClipRect({
      bounds: {
        bottomRight: { row: 0, col: 0 },
        topLeft: { row: 0, col: 0 },
      },
      layout,
      rect: { left: 0, width: 100 },
      resolveCell: () => ({
        backgroundColor: null,
        displayText: "",
        isBlank: true,
        isMerged: false,
      }),
      textAlign: "left",
      wrapStyle: "clip",
    })).toEqual({ left: 0, width: 100 });
    expect(getCanvasOverflowTextClipRectForReader({
      bounds: {
        bottomRight: { row: 0, col: 0 },
        topLeft: { row: 0, col: 0 },
      },
      layout,
      rect: { left: 0, width: 100 },
      resolveCellBackgroundColor: () => null,
      resolveCellDisplayText: () => "",
      resolveCellIsBlank: () => true,
      resolveCellIsMerged: () => false,
      resolveCellReadModel: () => ({}),
      textAlign: "left",
      wrapStyle: "clip",
    })).toEqual({ left: 0, width: 100 });

    const frameModel = createGridInteractionFrameModel({
      fillModel: {
        editingCell: null,
        selection: {
          activeCell: { row: 0, col: 0 },
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        },
      },
      layout,
      renderTransaction,
      tableModel: {
        activeCell: { row: 0, col: 0 },
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [],
      },
    });

    expect(frameModel.renderTransaction).toBe(renderTransaction);
    expect(frameModel.layout).toBe(layout);
    expect(typeof createGridFrameSnapshot).toBe("function");
    expect(typeof createGridRootHostModel).toBe("function");
    expect(typeof createGridRootScrollContentSize).toBe("function");
    expect(typeof createGridRootScrollbarModel).toBe("function");
    expect(typeof createGridRootScrollIntoViewController).toBe("function");
    expect(typeof createGridRootScrollModel).toBe("function");
    expect(typeof createGridRootWheelScrollController).toBe("function");
    expect(createGridFrameModel({
      borderState,
      cellModel: {
        sourceProvider: {
          createSource: () => {
            throw new Error("Unexpected cell source creation");
          },
          getReadModels: () => [],
        },
      },
      clipboardModel: {
        activeSheetId: "sheet-1",
        clipboard: null,
        clipboardMode: null,
        showClipboardOverlay: false,
      },
      fillModel: {
        editingCell: null,
        selection: {
          activeCell: { row: 0, col: 0 },
          ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        },
        spillAnchor: null,
      },
      headerSelection: {
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
      },
      layout,
      refHighlightModel: {
        activeSheetName: "Sheet1",
        editingSheetName: "Sheet1",
        formulaRefs: [],
      },
      renderTransaction,
      tableModel: {
        activeCell: { row: 0, col: 0 },
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [],
      },
      visibleWindow: renderTransaction.cellPanes[0]!.window,
    }).overlayCommandGroups).toHaveLength(6);
    expect(typeof createGridViewportCanvasModel).toBe("function");
    expect(typeof createGridViewportCanvasSurfaceController).toBe("function");
    expect(typeof paintGridViewportCanvasModel).toBe("function");
    expect(typeof paintGridViewportFrame).toBe("function");
  });
});
