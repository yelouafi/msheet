import { describe, expect, it } from "vitest";
import type {
  SelectionState,
  SpreadsheetTable,
} from "@msheet/core/types";
import {
  createGridRendererFillFromSessionSnapshot,
  createGridRendererTablesFromSessionSnapshot,
} from "../grid-renderer-session-snapshot";

const selection: SelectionState = {
  activeCell: { row: 4, col: 2 },
  ranges: [{
    start: { row: 4, col: 2 },
    end: { row: 4, col: 2 },
  }],
};

describe("grid renderer session snapshot", () => {
  it("derives the fill model from canonical session state", () => {
    const spillAnchor = {
      coord: { row: 2, col: 2 },
      state: {
        height: 3,
        width: 2,
      },
    };

    expect(createGridRendererFillFromSessionSnapshot({
      activeSheetId: "sheet-1",
      editingCell: { row: 5, col: 3 },
      selection,
      spillAnchor,
      tables: {},
    })).toEqual({
      editingCell: { row: 5, col: 3 },
      selection,
      spillAnchor,
    });
  });

  it("derives the active-sheet table model from canonical session state", () => {
    const activeTable = createTable("table-1", "sheet-1");
    const inactiveTable = createTable("table-2", "sheet-2");

    expect(createGridRendererTablesFromSessionSnapshot({
      activeSheetId: "sheet-1",
      editingCell: { row: 5, col: 3 },
      selection,
      spillAnchor: null,
      tables: {
        [activeTable.id]: activeTable,
        [inactiveTable.id]: inactiveTable,
      },
    })).toEqual({
      activeCell: selection.activeCell,
      activeSheetId: "sheet-1",
      editingCell: { row: 5, col: 3 },
      tables: [activeTable],
    });
  });
});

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
