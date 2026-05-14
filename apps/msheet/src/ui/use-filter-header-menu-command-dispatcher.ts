import { useCallback } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { FilterHeaderMenuCommand } from "./spreadsheet-ui-session";

export function useFilterHeaderMenuCommandDispatcher() {
  return useCallback((command: FilterHeaderMenuCommand): boolean => (
    useSpreadsheetStore.getState().dispatchFilterHeaderMenuCommand(command)
  ), []);
}
