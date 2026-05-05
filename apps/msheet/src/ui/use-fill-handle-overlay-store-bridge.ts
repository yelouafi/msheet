import {
  useSelectionSpillAnchor,
  type SelectionSpillAnchor,
} from "../store/fill-handle-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { CellCoord, SelectionState } from "./spreadsheet-ui-session";

export interface FillHandleOverlayStoreBridge {
  editingCell: CellCoord | null;
  selection: SelectionState;
  spillAnchor: SelectionSpillAnchor | null;
}

export function useFillHandleOverlayStoreBridge(): FillHandleOverlayStoreBridge {
  const selection = useSpreadsheetStore((state) => state.selection);
  const editingCell = useSpreadsheetStore((state) => state.editingCell);
  const spillAnchor = useSelectionSpillAnchor();

  return {
    editingCell,
    selection,
    spillAnchor,
  };
}
