import { describe, expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import { buildGridLayoutMetrics } from "@msheet/grid-layout";
import {
  createTableResizeDragController,
  createTableResizeDragModel,
  getTableResizeBoundsForSheetPoint,
  getTableResizeFrameBounds,
  getTableResizeLayoutRect,
  updateTableResizeDragModel,
} from "../table-resize-overlay";

function makeTable(style: Partial<NonNullable<SpreadsheetTable["style"]>> = {}): SpreadsheetTable {
  return {
    columns: [
      { id: "col-1", index: 0, name: "Product" },
      { id: "col-2", index: 1, name: "Qty" },
      { id: "col-3", index: 2, name: "Price" },
    ],
    hasHeaders: true,
    id: "table-1",
    name: "Table1",
    range: {
      end: { row: 2, col: 2 },
      start: { row: 0, col: 0 },
    },
    sheetId: "sheet-1",
    style: {
      bandedColumns: false,
      bandedRows: true,
      firstColumn: false,
      lastColumn: false,
      showFilterButtons: true,
      showHeaderRow: true,
      ...style,
    },
  };
}

describe("table resize overlay model", () => {
  it("frames hidden-header table resize previews from the visible row", () => {
    const layout = buildGridLayoutMetrics({
      cols: 6,
      columnWidths: {},
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      hiddenColumns: {},
      hiddenRows: {},
      rowHeights: {},
      rows: 6,
    });
    const bounds = {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 4, col: 3 },
    };

    const hiddenHeaderFrameBounds = getTableResizeFrameBounds(
      makeTable({ showHeaderRow: false }),
      bounds,
    );
    expect(hiddenHeaderFrameBounds).toEqual({
      topLeft: { row: 1, col: 0 },
      bottomRight: { row: 4, col: 3 },
    });
    expect(getTableResizeLayoutRect(layout, hiddenHeaderFrameBounds)).toMatchObject({
      top: 24,
      height: 96,
    });

    const visibleHeaderFrameBounds = getTableResizeFrameBounds(
      makeTable({ showHeaderRow: true }),
      bounds,
    );
    expect(visibleHeaderFrameBounds).toEqual(bounds);
    expect(getTableResizeLayoutRect(layout, visibleHeaderFrameBounds)).toMatchObject({
      top: 0,
      height: 120,
    });
  });

  it("resolves resize bounds from the nearest sheet boundary", () => {
    const layout = buildGridLayoutMetrics({
      cols: 6,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 6,
    });
    const initialBounds = {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 2 },
    };

    expect(getTableResizeBoundsForSheetPoint(layout, initialBounds, 345, 108)).toEqual({
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 4, col: 2 },
    });
    expect(getTableResizeBoundsForSheetPoint(layout, initialBounds, 370, 108)).toEqual({
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 4, col: 3 },
    });
  });

  it("updates table resize drag previews from sheet points", () => {
    const layout = buildGridLayoutMetrics({
      cols: 6,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 6,
    });
    const model = createTableResizeDragModel(makeTable());

    expect(model).toEqual({
      initialBounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 2, col: 2 },
      },
      preview: {
        tableId: "table-1",
        bounds: {
          topLeft: { row: 0, col: 0 },
          bottomRight: { row: 2, col: 2 },
        },
      },
      tableId: "table-1",
    });

    expect(updateTableResizeDragModel({
      layout,
      model,
      sheetPoint: { x: 455, y: 130 },
    }).preview).toEqual({
      tableId: "table-1",
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 4, col: 4 },
      },
    });

    expect(updateTableResizeDragModel({
      layout,
      model,
      sheetPoint: null,
    })).toBe(model);
  });

  it("exposes the standard renderer drag lifecycle controller shape", () => {
    const layout = buildGridLayoutMetrics({
      cols: 6,
      defaultColumnWidth: 100,
      defaultRowHeight: 24,
      rows: 6,
    });
    const controller = createTableResizeDragController({
      layout,
      table: makeTable(),
    });

    const model = controller.start();
    const moved = controller.update({
      model,
      target: { x: 455, y: 130 },
    });

    expect(controller.getPreview(moved)).toEqual({
      tableId: "table-1",
      bounds: {
        topLeft: { row: 0, col: 0 },
        bottomRight: { row: 4, col: 4 },
      },
    });

    expect(controller.stop({
      commit: true,
      model: moved,
      target: null,
    })).toEqual({
      intent: {
        kind: "commit-table-resize",
        preview: {
          tableId: "table-1",
          bounds: {
            topLeft: { row: 0, col: 0 },
            bottomRight: { row: 4, col: 4 },
          },
        },
      },
      model: null,
    });
  });
});
