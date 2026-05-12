import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { createGridRenderController } from "../grid-render-controller";

describe("grid render controller", () => {
  it("routes render transactions and geometry through one facade", () => {
    const controller = createGridRenderController();
    const layout = buildGridLayoutMetrics({
      cols: 5,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 5,
    });
    const renderTransaction = controller.buildRenderTransaction({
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
    expect(controller.getSheetPointFromGridPoint({
      point: { x: 70, y: 36 },
      renderTransaction,
    })).toEqual({ x: 50, y: 60 });
    expect(controller.getSheetOverlayRenderGeometry(
      renderTransaction,
      { height: 24, left: 100, top: 48, width: 100 },
    )).toMatchObject({
      paneId: "body",
      stickyX: false,
      stickyY: false,
    });
    const buttonModel = controller.createSheetOverlayButtonModel({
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
    expect(controller.getOverlayPaneStickyAxes(buttonModel!)).toEqual({
      stickyX: false,
      stickyY: false,
    });
    const borderState = controller.parseBorderOverlayState({
      borderEdgesKey: "{}",
      filteredRowsKey: "{}",
      hiddenColumnsKey: "{}",
      hiddenRowsKey: "{}",
      mergesKey: "{}",
    });
    expect(controller.createBorderOverlayCommands({
      layout,
      renderTransaction,
      state: borderState,
    })).toEqual([]);
    expect(controller.getCanvasCellWrapStyle(undefined)).toBe("overflow");
    expect(controller.createCanvasCellModelSource({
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
    const sourceProvider = controller.createCanvasCellSourceProvider({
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
    expect(controller.getCanvasOverflowTextClipRect({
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
    expect(controller.getCanvasOverflowTextClipRectForReader({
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

    const frameModel = controller.createInteractionFrame({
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
    expect(typeof controller.createFrameSnapshot).toBe("function");
    expect(typeof controller.createFrameModelsFromSections).toBe("function");
    expect(typeof controller.createFrameSnapshotFromSections).toBe("function");
    expect(typeof controller.createFrameSnapshotSource).toBe("function");
    expect(typeof controller.createInteractionFrameFromSections).toBe("function");
    expect(typeof controller.createRootHostModel).toBe("function");
    expect(typeof controller.createRootScrollContentSize).toBe("function");
    expect(typeof controller.createRootScrollbarModel).toBe("function");
    expect(typeof controller.createRootScrollIntoViewController).toBe("function");
    expect(typeof controller.createRootScrollModel).toBe("function");
    expect(typeof controller.createRootVirtualScrollController).toBe("function");
    expect(typeof controller.createRootViewportController).toBe("function");
    expect(typeof controller.createRootWheelScrollController).toBe("function");
    expect(controller.createFrameModel({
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
    expect(typeof controller.createViewportCanvasModel).toBe("function");
    expect(typeof controller.createViewportCanvasSurfaceController).toBe("function");
    expect(typeof controller.paintGridViewportCanvasModel).toBe("function");
    expect(typeof controller.paintGridViewportFrame).toBe("function");
  });
});
