import type {
  RectBounds,
  SpreadsheetTable,
  SpreadsheetTableStructureCommand,
  SpreadsheetTableTotalFunction,
} from "@msheet/session";
import { interaction, session } from "./spreadsheet-runtime";

export function dispatchTableStructureCommand(
  command: SpreadsheetTableStructureCommand,
): SpreadsheetTable | null {
  const table = session.dispatchTableStructureCommand(command);
  if (table) {
    interaction.focusGrid();
  }
  return table;
}

export function resizeTable(
  tableIdOrName: string,
  bounds: RectBounds,
): SpreadsheetTable | null {
  return dispatchTableStructureCommand({
    kind: "resizeTable",
    tableId: tableIdOrName,
    bounds,
  });
}

export function setTableColumnTotal(
  tableIdOrName: string,
  columnIdOrIndex: string | number,
  totalFunction: SpreadsheetTableTotalFunction,
): SpreadsheetTable | null {
  return dispatchTableStructureCommand({
    kind: "setTableColumnTotal",
    tableId: tableIdOrName,
    columnIdOrIndex,
    totalFunction,
  });
}
