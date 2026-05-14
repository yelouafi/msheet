import { describe, expect, it } from "vitest";
import type {
  CellCoord,
  CellData,
  SelectionState,
  SpreadsheetTable,
} from "@msheet/core/types";
import {
  createGridRendererFillFromSessionAdapter,
  createGridRendererTablesFromSessionAdapter,
  type GridRendererSessionAdapter,
} from "../grid-renderer-session-adapter";

const selection: SelectionState = {
  activeCell: { row: 4, col: 2 },
  ranges: [{
    start: { row: 4, col: 2 },
    end: { row: 4, col: 2 },
  }],
};

describe("grid renderer session adapter", () => {
  it("derives the fill model and spill anchor from session data", () => {
    const adapter = createAdapter({
      cells: {
        "4:2": {
          input: "=A1:B3",
          spill: {
            anchor: { row: 2, col: 2 },
            kind: "child",
          },
          value: null,
        },
        "2:2": {
          input: "=A1:B3",
          spill: {
            height: 3,
            kind: "anchor",
            width: 2,
          },
          value: null,
        },
      },
      editingCell: { row: 5, col: 3 },
    });

    expect(createGridRendererFillFromSessionAdapter(adapter)).toEqual({
      editingCell: { row: 5, col: 3 },
      selection,
      spillAnchor: {
        coord: { row: 2, col: 2 },
        state: {
          height: 3,
          width: 2,
        },
      },
    });
  });

  it("derives the active-sheet table model from session data", () => {
    const activeTable = createTable("table-1", "sheet-1");
    const inactiveTable = createTable("table-2", "sheet-2");

    expect(createGridRendererTablesFromSessionAdapter(createAdapter({
      editingCell: { row: 5, col: 3 },
      tables: {
        [activeTable.id]: activeTable,
        [inactiveTable.id]: inactiveTable,
      },
    }))).toEqual({
      activeCell: selection.activeCell,
      activeSheetId: "sheet-1",
      editingCell: { row: 5, col: 3 },
      tables: [activeTable],
    });
  });
});

function createAdapter({
  activeSheetId = "sheet-1",
  cells = {},
  editingCell = null,
  tables = {},
}: {
  activeSheetId?: string;
  cells?: Record<string, CellData>;
  editingCell?: CellCoord | null;
  tables?: Record<string, SpreadsheetTable>;
} = {}): GridRendererSessionAdapter {
  return {
    getDocumentState: () => ({
      tables,
    }),
    getState: () => ({
      activeSheetId,
      editingCell,
      selection,
    }),
    getStoredCellData: (row, col) => cells[`${row}:${col}`],
  };
}

function createTable(
  id: string,
  sheetId: string,
): SpreadsheetTable {
  return {
    columns: [],
    hasHeaders: true,
    id,
    name: id,
    range: {
      start: { row: 1, col: 1 },
      end: { row: 4, col: 3 },
    },
    sheetId,
  };
}
