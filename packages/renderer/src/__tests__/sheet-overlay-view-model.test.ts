import { describe, expect, it } from "vitest";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import { getSheetOverlayHostLocalRect } from "../sheet-overlay-view-model";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};

describe("sheet overlay view model", () => {
  it("keeps host-local overlay rects in the sheet surface when panes are already localized", () => {
    const layout = buildGridLayoutMetrics({
      cols: 4,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 4,
    });
    const transaction = buildGridRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 260,
      },
    });
    const localizedTransaction = {
      ...transaction,
      cellPanes: transaction.cellPanes.map((pane) => ({
        ...pane,
        viewportRect: {
          ...pane.viewportRect,
          left: pane.viewportRect.left - transaction.sheetSurfaceRect.left,
          top: pane.viewportRect.top - transaction.sheetSurfaceRect.top,
        },
      })),
    };

    expect(getSheetOverlayHostLocalRect(localizedTransaction, {
      rect: {
        height: 16,
        left: 80,
        top: 4,
        width: 16,
      },
    })).toEqual({
      height: 16,
      left: 80,
      top: 4,
      width: 16,
    });
  });
});
