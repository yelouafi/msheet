import { describe, expect, it } from "vitest";
import type { SelectionState } from "@msheet/core/types";
import {
  isGridSelectionCellSelected,
  isGridSelectionWholeColumn,
  isGridSelectionWholeRow,
  resolveGridBodyContextMenuTarget,
  resolveGridHeaderContextMenuIntent,
  resolveGridHeaderCursor,
  resolveGridHeaderDoubleClickIntent,
  resolveGridHeaderMouseDownIntent,
} from "../grid-interaction-intents";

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
});
