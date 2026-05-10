import { describe, expect, it } from "vitest";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import type { BorderOverlayState } from "../border-overlay";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import type { CellCoord, SelectionState } from "@msheet/core/types";
import { createGridFrameModel } from "../grid-frame-model";
import { buildGridRenderTransaction } from "../transaction";

const chrome = {
  columnHeaderHeight: 24,
  rowHeaderWidth: 50,
};
const activeCell: CellCoord = { row: 0, col: 0 };
const selection: SelectionState = {
  activeCell,
  ranges: [{
    start: activeCell,
    end: activeCell,
  }],
};
const emptyBorderState: BorderOverlayState = {
  borderEdges: {},
  hiddenColumns: {},
  hiddenRows: {},
  merges: {},
};

describe("grid frame model", () => {
  it("assembles overlay command groups around prebuilt app cell and table models", () => {
    const layout = createLayout();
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
    const bodyPane = renderTransaction.cellPanes.find((pane) => pane.id === "body");
    if (!bodyPane) throw new Error("Expected body pane");

    const model = createGridFrameModel({
      borderState: emptyBorderState,
      cellPanes: [{ pane: bodyPane, cells: [] }],
      clipboardModel: {
        activeSheetId: "sheet-1",
        clipboard: {
          bounds: {
            topLeft: activeCell,
            bottomRight: activeCell,
          },
          sourceSheetId: "sheet-1",
        },
        clipboardMode: "copy",
        showClipboardOverlay: true,
      },
      fillModel: {
        editingCell: null,
        selection,
        spillAnchor: null,
      },
      headerSelection: selection,
      layout,
      refHighlightModel: {
        activeSheetName: "Sheet1",
        editingSheetName: "Sheet1",
        formulaRefs: [],
      },
      renderTransaction,
      tableRegions: [],
      tableResizeModel: {
        activeCell,
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [],
      },
      visibleWindow: bodyPane.window,
    });

    expect(model.cellPanes).toEqual([{ pane: bodyPane, cells: [] }]);
    expect(model.tableRegions).toEqual([]);
    expect(model.overlayCommandGroups).toHaveLength(6);
    expect(model.overlayCommandGroups[1]?.length).toBeGreaterThan(0);
    expect(model.overlayCommandGroups[3]?.length).toBeGreaterThan(0);
  });

  it("suppresses selection commands while editing", () => {
    const layout = createLayout();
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
    const bodyPane = renderTransaction.cellPanes.find((pane) => pane.id === "body");
    if (!bodyPane) throw new Error("Expected body pane");

    const model = createGridFrameModel({
      borderState: emptyBorderState,
      cellPanes: [{ pane: bodyPane, cells: [] }],
      clipboardModel: {
        activeSheetId: "sheet-1",
        clipboard: null,
        clipboardMode: null,
        showClipboardOverlay: false,
      },
      fillModel: {
        editingCell: activeCell,
        selection,
        spillAnchor: null,
      },
      headerSelection: selection,
      layout,
      refHighlightModel: {
        activeSheetName: "Sheet1",
        editingSheetName: "Sheet1",
        formulaRefs: [],
      },
      renderTransaction,
      tableRegions: [],
      tableResizeModel: {
        activeCell,
        activeSheetId: "sheet-1",
        editingCell: null,
        tables: [],
      },
      visibleWindow: bodyPane.window,
    });

    expect(model.overlayCommandGroups[3]).toEqual([]);
  });
});

function createLayout() {
  return buildGridLayoutMetrics({
    cols: 6,
    rows: 6,
    defaultColumnWidth: DEFAULT_COL_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
  });
}
