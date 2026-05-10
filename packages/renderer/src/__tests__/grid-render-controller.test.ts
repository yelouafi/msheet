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
  });
});
