import { describe, expect, it } from "vitest";
import type {
  GridFrameCellsSource,
  GridFrameHeaderSource,
  GridFrameOverlaySource,
  GridFrameTableSource,
} from "../grid-frame-source";
import { createGridRendererCellSource } from "../grid-renderer-cell-source";
import { buildGridLayoutMetrics } from "../spreadsheet-ui-layout";
import { createGridFrameSnapshotSectionsFromRendererSnapshot } from "../spreadsheet-ui-renderer";
import type {
  CellData,
  CellReadContext,
  CellReadModel,
  RectBounds,
  SelectionState,
} from "../spreadsheet-ui-session";

const selection: SelectionState = {
  activeCell: { row: 0, col: 0 },
  ranges: [{
    start: { row: 0, col: 0 },
    end: { row: 0, col: 0 },
  }],
};

describe("grid renderer cell source", () => {
  it("lets renderer create the canvas cell provider from app cell semantics", () => {
    const layout = buildGridLayoutMetrics({
      cols: 4,
      rows: 4,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
    });
    const cell = createCell("Hello");
    const readModel = createReadModel(cell);
    const bounds = readModel.bounds;
    const readContext = {} as CellReadContext;
    const getReadModelsCalls: unknown[] = [];
    const cells: GridFrameCellsSource = {
      displaySettings: {
        dateOrderPreference: "browser",
        decimalSeparator: "",
        functionLanguage: "",
        locale: "en-US",
        thousandsSeparator: "",
      },
      reader: {
        createReadContext: () => readContext,
        getCellReadModel: (row, col) => createReadModel(undefined, row, col),
        getCellReadModels: (requestedBounds, options) => {
          getReadModelsCalls.push({ bounds: requestedBounds, options });
          return [readModel];
        },
      },
      renderKey: "cells-v1",
    };
    const overlays = createOverlays();
    const headers: GridFrameHeaderSource = {
      ranges: selection.ranges,
    };
    const tables: GridFrameTableSource = {
      activeCell: selection.activeCell,
      activeSheetId: "sheet-1",
      editingCell: null,
      tables: [],
    };

    const snapshotSections = createGridFrameSnapshotSectionsFromRendererSnapshot({
      cells: {
        cellSource: createGridRendererCellSource(layout, cells),
      },
      headers,
      layout,
      overlays,
      tables,
    });

    expect(snapshotSections.overlays.borderOverlayKeys).toBe(overlays.borderOverlayKeys);
    expect(snapshotSections.overlays.clipboardModel).toBe(overlays.clipboard);
    expect(snapshotSections.overlays.fillModel).toBe(overlays.fill);
    expect(snapshotSections.overlays.refHighlightModel).toBe(overlays.referenceHighlights);
    expect(snapshotSections.headers.headerSelection).toBe(headers);
    expect(snapshotSections.tables.tableModel).toBe(tables);
    expect(snapshotSections.cells.cellSourceProvider.getReadModels(bounds)).toEqual([readModel]);
    expect(getReadModelsCalls).toEqual([{
      bounds,
      options: {
        context: readContext,
      },
    }]);

    const source = snapshotSections.cells.cellSourceProvider.createSource(readModel, {
      left: 0,
      top: 0,
      width: 100,
      height: 24,
    });

    expect(source?.displayText).toBe("Hello");
    expect(source?.textAlign).toBe("left");
    expect(source?.textColorOverride).toBe("#ff0000");
  });
});

function createOverlays(): GridFrameOverlaySource {
  return {
    borderOverlayKeys: {
      borderEdgesKey: "{}",
      filteredRowsKey: "{}",
      hiddenColumnsKey: "{}",
      hiddenRowsKey: "{}",
      mergesKey: "{}",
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
    referenceHighlights: {
      activeSheetName: "Sheet1",
      editingSheetName: "Sheet1",
      formulaRefs: [],
    },
  };
}

function createCell(value: string): CellData {
  return {
    input: value,
    value,
    format: {
      textColor: "#ff0000",
    },
  };
}

function createReadModel(
  cell: CellData | undefined,
  row = 0,
  col = 0,
): CellReadModel {
  return {
    anchor: { row, col },
    bounds: createCellBounds(row, col),
    cell,
    coord: { row, col },
    isActive: row === 0 && col === 0,
    isAnchor: true,
    isCovered: false,
    isEditing: false,
    isMerged: false,
    isSelected: row === 0 && col === 0,
  };
}

function createCellBounds(row: number, col: number): RectBounds {
  return {
    topLeft: { row, col },
    bottomRight: { row, col },
  };
}
