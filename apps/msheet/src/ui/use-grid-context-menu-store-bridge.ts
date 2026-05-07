import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useGridContextMenuStoreBridge() {
  const clipboard = useSpreadsheetStore((s) => s.clipboard);
  const clipboardMode = useSpreadsheetStore((s) => s.clipboardMode);
  const selection = useSpreadsheetStore((s) => s.selection);
  const canCreateFilter = useSpreadsheetStore((s) => s.canCreateRangeFilter());
  const canFilterByCellValue = useSpreadsheetStore((s) => s.canFilterBySelectedCellValue());
  const canClearFilter = useSpreadsheetStore((s) => s.canClearRangeFilters());

  return useMemo(() => ({
    canClearFilter,
    canCreateFilter,
    canFilterByCellValue,
    canInsertClipboardCells: !!clipboard && !!clipboardMode,
    canPasteSpecial: !!clipboard && !!clipboardMode,
    clipboardMode,
    selection,
  }), [
    canClearFilter,
    canCreateFilter,
    canFilterByCellValue,
    clipboard,
    clipboardMode,
    selection,
  ]);
}
