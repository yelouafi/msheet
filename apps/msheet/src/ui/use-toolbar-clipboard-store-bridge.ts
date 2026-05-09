import { useCallback } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { SpreadsheetPasteSpecialMode } from "./spreadsheet-ui-session";
import { useGridFocusReturn } from "./use-grid-focus-return";

export interface ToolbarClipboardStoreBridge {
  hasClipboard: boolean;
  pasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
}

export function useToolbarClipboardStoreBridge(): ToolbarClipboardStoreBridge {
  const clipboard = useSpreadsheetStore((state) => state.clipboard);
  const clipboardMode = useSpreadsheetStore((state) => state.clipboardMode);
  const rawPasteSpecial = useSpreadsheetStore((state) => state.pasteSpecial);
  const returnFocusToGrid = useGridFocusReturn();
  const pasteSpecial = useCallback<ToolbarClipboardStoreBridge["pasteSpecial"]>(
    (...args) => {
      const result = rawPasteSpecial(...args);
      returnFocusToGrid();
      return result;
    },
    [rawPasteSpecial, returnFocusToGrid],
  );

  return {
    hasClipboard: clipboard !== null && clipboardMode !== null,
    pasteSpecial,
  };
}
