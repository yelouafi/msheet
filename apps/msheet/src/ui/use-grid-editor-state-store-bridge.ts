import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { CellCoord } from "./spreadsheet-ui-session";

export interface GridEditorStateStoreBridge {
  editingCell: CellCoord | null;
}

export function useGridEditorStateStoreBridge(): GridEditorStateStoreBridge {
  const editingCell = useSpreadsheetStore((state) => state.editingCell);

  return {
    editingCell,
  };
}
