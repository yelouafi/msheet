import { getGridContextMenuModel } from "../store/grid-context-menu-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useGridContextMenuModel() {
  useSpreadsheetStore();
  return getGridContextMenuModel();
}
