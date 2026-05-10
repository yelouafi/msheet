import { describe, expect, it } from "vitest";
import type { SelectionState } from "@msheet/core/types";
import {
  GRID_TABLE_COLUMN_SELECTION_CURSOR,
  GRID_TABLE_ROW_SELECTION_CURSOR,
  isGridSelectionCellSelected,
  isGridSelectionWholeColumn,
  isGridSelectionWholeRow,
  resolveGridBodyOverlayCursor,
  resolveGridBodyOverlayPointerDownIntent,
  resolveGridBodyContextMenuTarget,
  resolveGridHeaderContextMenuIntent,
  resolveGridHeaderCursor,
  resolveGridHeaderDoubleClickIntent,
  resolveGridHeaderMouseDownIntent,
  resolveGridTableSelectionCursor,
  resolveGridTableSelectionPointerDownIntent,
  shouldResolveGridFullTableSelectionHit,
} from "../grid-interaction-intents";
import type { GridInteractionBodyOverlayHit } from "../grid-interaction-hit-testing";
import type { TableSelectionHit } from "../table-selection-hit-testing";

describe("grid interaction intents", () => {
  it("classifies body context menu targets from selection state", () => {
    const rowSelection: SelectionState = {
      activeCell: { row: 2, col: 0 },
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 4, col: 9 } }],
    };
    expect(isGridSelectionWholeRow(rowSelection, 3, 10)).toBe(true);
    expect(resolveGridBodyContextMenuTarget({
      cols: 10,
      coord: { row: 3, col: 5 },
      rows: 100,
      selection: rowSelection,
    })).toEqual({
      coord: { row: 3, col: 5 },
      kind: "row",
      selected: true,
    });

    const columnSelection: SelectionState = {
      activeCell: { row: 0, col: 1 },
      ranges: [{ start: { row: 0, col: 1 }, end: { row: 99, col: 3 } }],
    };
    expect(isGridSelectionWholeColumn(columnSelection, 2, 100)).toBe(true);
    expect(resolveGridBodyContextMenuTarget({
      cols: 10,
      coord: { row: 6, col: 2 },
      rows: 100,
      selection: columnSelection,
    })).toEqual({
      coord: { row: 6, col: 2 },
      kind: "column",
      selected: true,
    });

    const cellSelection: SelectionState = {
      activeCell: { row: 1, col: 1 },
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 2, col: 2 } }],
    };
    expect(isGridSelectionCellSelected(cellSelection, { row: 2, col: 2 })).toBe(true);
    expect(resolveGridBodyContextMenuTarget({
      cols: 10,
      coord: { row: 2, col: 2 },
      rows: 100,
      selection: cellSelection,
    })).toEqual({
      coord: { row: 2, col: 2 },
      kind: "cell",
      selected: true,
    });
  });

  it("classifies header hits into app-executable intents", () => {
    expect(resolveGridHeaderCursor({
      col: 1,
      kind: "column",
      resizeCol: 1,
      resizeWidth: 72,
    })).toBe("col-resize");

    expect(resolveGridHeaderMouseDownIntent({
      additive: false,
      hit: { kind: "corner" },
      shift: false,
    })).toEqual({ kind: "select-all" });

    expect(resolveGridHeaderMouseDownIntent({
      additive: true,
      hit: {
        col: 2,
        kind: "column",
        resizeCol: null,
        resizeWidth: 0,
      },
      shift: false,
    })).toEqual({
      additive: true,
      col: 2,
      kind: "select-column",
      shift: false,
    });

    expect(resolveGridHeaderMouseDownIntent({
      additive: false,
      hit: {
        kind: "row",
        resizeHeight: 24,
        resizeRow: 4,
        row: 4,
      },
      shift: true,
    })).toEqual({
      kind: "resize-row",
      row: 4,
      startHeight: 24,
    });

    expect(resolveGridHeaderDoubleClickIntent({
      col: 3,
      kind: "column",
      resizeCol: 3,
      resizeWidth: 96,
    })).toEqual({
      col: 3,
      kind: "autofit-column",
    });

    expect(resolveGridHeaderContextMenuIntent({
      kind: "row",
      resizeHeight: 24,
      resizeRow: null,
      row: 7,
    })).toEqual({
      kind: "row",
      row: 7,
    });
  });

  it("classifies body overlay hits into cursors and drag intents", () => {
    const table = {
      columns: [],
      hasHeaders: true,
      id: "table-1",
      name: "Table1",
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
      sheetId: "sheet-1",
    };
    const tableResizeHit: GridInteractionBodyOverlayHit = {
      cursor: "nwse-resize",
      handleBounds: {
        rect: { height: 8, left: 10, top: 10, width: 8 },
      },
      kind: "table-resize",
      table,
    };

    expect(resolveGridBodyOverlayCursor(tableResizeHit)).toBe("nwse-resize");
    expect(resolveGridBodyOverlayPointerDownIntent(tableResizeHit)).toEqual({
      kind: "table-resize-drag",
      table,
    });

    expect(resolveGridBodyOverlayPointerDownIntent({
      cursor: "crosshair",
      fillHandleRect: { height: 7, left: 20, top: 20, width: 7 },
      frame: {
        rect: { height: 24, left: 0, top: 0, width: 64 },
        sides: {
          bottom: null,
          left: null,
          right: null,
          top: null,
        },
      },
      kind: "fill-handle",
    })).toEqual({ kind: "fill-drag" });
  });

  it("classifies table selection hits into cursors and selected ranges", () => {
    const selection: SelectionState = {
      activeCell: { row: 1, col: 1 },
      ranges: [{ start: { row: 1, col: 1 }, end: { row: 3, col: 1 } }],
    };
    const dataHit: TableSelectionHit = {
      bounds: {
        bottomRight: { row: 3, col: 1 },
        topLeft: { row: 1, col: 1 },
      },
      includeHeaders: false,
      kind: "column",
      tableId: "table-1",
    };
    const fullHit: TableSelectionHit = {
      bounds: {
        bottomRight: { row: 3, col: 1 },
        topLeft: { row: 0, col: 1 },
      },
      includeHeaders: true,
      kind: "column",
      tableId: "table-1",
    };

    expect(shouldResolveGridFullTableSelectionHit(dataHit)).toBe(true);
    expect(resolveGridTableSelectionCursor(dataHit)).toBe(GRID_TABLE_COLUMN_SELECTION_CURSOR);
    expect(resolveGridTableSelectionCursor({
      ...dataHit,
      kind: "row",
    })).toBe(GRID_TABLE_ROW_SELECTION_CURSOR);
    expect(resolveGridTableSelectionPointerDownIntent({
      dataHit,
      detail: 1,
      fullHit,
      selection,
    })).toEqual({
      cursor: GRID_TABLE_COLUMN_SELECTION_CURSOR,
      hit: fullHit,
      kind: "select-table-range",
    });

    expect(resolveGridTableSelectionPointerDownIntent({
      dataHit,
      detail: 1,
      fullHit,
      selection: {
        activeCell: { row: 9, col: 9 },
        ranges: [{ start: { row: 9, col: 9 }, end: { row: 9, col: 9 } }],
      },
    })).toEqual({
      cursor: GRID_TABLE_COLUMN_SELECTION_CURSOR,
      hit: dataHit,
      kind: "select-table-range",
    });
  });
});
