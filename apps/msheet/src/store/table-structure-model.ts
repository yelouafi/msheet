import type {
  RectBounds,
  SpreadsheetTable,
  SpreadsheetTableTotalFunction,
} from "@msheet/session";
import { interaction, session } from "./spreadsheet-runtime";

export function resizeTable(
  tableIdOrName: string,
  bounds: RectBounds,
): SpreadsheetTable | null {
  const table = session.resizeTable(tableIdOrName, bounds);
  if (table) {
    interaction.focusGrid();
    session.dismissClipboardOverlay();
  }
  return table;
}

export function setTableColumnTotal(
  tableIdOrName: string,
  columnIdOrIndex: string | number,
  totalFunction: SpreadsheetTableTotalFunction,
): SpreadsheetTable | null {
  const table = session.setTableColumnTotal(
    tableIdOrName,
    columnIdOrIndex,
    totalFunction,
  );
  if (table) {
    interaction.focusGrid();
    session.dismissClipboardOverlay();
  }
  return table;
}
