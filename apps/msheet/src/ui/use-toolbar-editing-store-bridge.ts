import { useSpreadsheetStore } from "../store/spreadsheet-store";

export interface ToolbarEditingStoreBridge {
  isEditing: boolean;
}

export function useToolbarEditingStoreBridge(): ToolbarEditingStoreBridge {
  const editingCell = useSpreadsheetStore((state) => state.editingCell);

  return {
    isEditing: editingCell !== null,
  };
}
