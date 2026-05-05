import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { SelectionState } from "./spreadsheet-ui-session";

export function useHeaderCanvasSelection(): SelectionState {
  return useSpreadsheetStore((state) => state.selection);
}
