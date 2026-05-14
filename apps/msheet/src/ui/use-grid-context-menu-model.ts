import { getGridContextMenuModel } from "../store/grid-context-menu-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { GridContextMenuKind } from "./grid-context-menu-types";

export function useGridContextMenuModel(kind: GridContextMenuKind | null) {
  useSpreadsheetStore();
  return kind ? getGridContextMenuModel(kind) : null;
}
