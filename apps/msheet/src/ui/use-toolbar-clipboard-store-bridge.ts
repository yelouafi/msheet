import { useCallback } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { pasteSpecial as pasteSpecialCommand } from "../store/toolbar-clipboard-model";
import type { SpreadsheetPasteSpecialMode } from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";

export interface ToolbarClipboardStoreBridge {
  hasClipboard: boolean;
  pasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
}

export function useToolbarClipboardStoreBridge(): ToolbarClipboardStoreBridge {
  const clipboard = useSpreadsheetStore((state) => state.clipboard);
  const clipboardMode = useSpreadsheetStore((state) => state.clipboardMode);
  const returnFocusToGrid = useGridFocusReturn();
  const pasteSpecial = useCallback<ToolbarClipboardStoreBridge["pasteSpecial"]>(
    (mode) => {
      pasteSpecialCommand(mode);
      returnFocusToGrid();
    },
    [returnFocusToGrid],
  );

  return {
    hasClipboard: clipboard !== null && clipboardMode !== null,
    pasteSpecial,
  };
}
