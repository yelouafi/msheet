import { useCallback } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { SpreadsheetTableTotalRowCommand } from "./spreadsheet-ui-session";

export function useTableTotalRowCommandDispatcher() {
  return useCallback((command: SpreadsheetTableTotalRowCommand) => (
    useSpreadsheetStore.getState().dispatchTableTotalRowCommand(command)
  ), []);
}
