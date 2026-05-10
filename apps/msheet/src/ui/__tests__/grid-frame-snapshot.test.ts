import { describe, expect, it } from "vitest";
import {
  buildGridLayoutMetrics,
  type GridWindow,
} from "../spreadsheet-ui-layout";
import { gridRenderController } from "../grid-render-controller";
import type { GridRenderTransaction } from "../spreadsheet-ui-renderer";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  type CellCoord,
  type SelectionState,
} from "../spreadsheet-ui-session";
import {
  createGridFrameSnapshot,
  type GridFrameCellReader,
  type GridFrameDisplaySettings,
  type GridFrameSourceSnapshot,
} from "../grid-frame-snapshot";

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
const displaySettings: GridFrameDisplaySettings = {
  dateOrderPreference: "browser",
  decimalSeparator: ".",
  functionLanguage: "en",
  locale: "en-US",
  thousandsSeparator: ",",
};
const emptyCellReader: GridFrameCellReader = {
  createReadContext: () => null as unknown as ReturnType<GridFrameCellReader["createReadContext"]>,
  getCellReadModel: () => null as unknown as ReturnType<GridFrameCellReader["getCellReadModel"]>,
  getCellReadModels: () => [],
};

describe("grid frame snapshot", () => {
  it("assembles pane cells, table regions, and overlay command groups from a source snapshot", () => {
    const layout = createLayout();
    const renderTransaction = gridRenderController.buildRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 260,
      },
    });
    const source = createSource();

    const snapshot = createGridFrameSnapshot({
      fillPreview: null,
      freeze: renderTransaction.freeze,
      layout,
      renderTransaction,
      source,
      tableResizePreview: null,
      visibleWindow: getVisibleWindow(renderTransaction),
    });

    expect(snapshot.headerSelection).toBe(source.headerSelection);
    expect(snapshot.layout).toBe(layout);
    expect(snapshot.renderTransaction).toBe(renderTransaction);
    expect(snapshot.cellPanes.map((entry) => entry.pane.id)).toEqual(["body"]);
    expect(snapshot.cellPanes[0]?.cells).toEqual([]);
    expect(snapshot.tableRegions).toEqual([]);
    expect(snapshot.overlayCommandGroups).toHaveLength(6);
    expect(snapshot.overlayCommandGroups[1]?.length).toBeGreaterThan(0);
    expect(snapshot.overlayCommandGroups[3]?.length).toBeGreaterThan(0);
  });

  it("suppresses selection visuals while a cell editor is active", () => {
    const layout = createLayout();
    const renderTransaction = gridRenderController.buildRenderTransaction({
      chrome,
      layout,
      viewport: {
        height: 160,
        scrollLeft: 0,
        scrollTop: 0,
        width: 260,
      },
    });
    const source = createSource({
      fillModel: {
        editingCell: { row: 0, col: 0 },
        selection,
        spillAnchor: null,
      },
    });

    const snapshot = createGridFrameSnapshot({
      fillPreview: null,
      freeze: renderTransaction.freeze,
      layout,
      renderTransaction,
      source,
      tableResizePreview: null,
      visibleWindow: getVisibleWindow(renderTransaction),
    });

    expect(snapshot.overlayCommandGroups[3]).toEqual([]);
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

function createSource(
  overrides: Partial<GridFrameSourceSnapshot> = {},
): GridFrameSourceSnapshot {
  const activeCell: CellCoord = { row: 0, col: 0 };

  return {
    borderOverlayKeys: {
      borderEdgesKey: "{}",
      filteredRowsKey: "{}",
      hiddenColumnsKey: "{}",
      hiddenRowsKey: "{}",
      mergesKey: "{}",
    },
    cellReader: emptyCellReader,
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
    displaySettings,
    fillModel: {
      editingCell: null,
      selection,
      spillAnchor: null,
    },
    headerSelection: selection,
    refHighlightModel: {
      activeSheetName: "Sheet1",
      editingSheetName: "Sheet1",
      formulaRefs: [],
    },
    renderKey: "test-render",
    tableModel: {
      activeCell,
      activeSheetId: "sheet-1",
      editingCell: null,
      tables: [],
    },
    ...overrides,
  };
}

function getVisibleWindow(
  renderTransaction: GridRenderTransaction,
): GridWindow {
  const bodyPane = renderTransaction.cellPanes.find((pane) => pane.id === "body");
  if (!bodyPane) throw new Error("Expected body pane");
  return bodyPane.window;
}
