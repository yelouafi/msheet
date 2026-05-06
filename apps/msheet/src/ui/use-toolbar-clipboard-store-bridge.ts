import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { SpreadsheetPasteSpecialMode } from "./spreadsheet-ui-session";

export interface ToolbarClipboardStoreBridge {
  hasClipboard: boolean;
  pasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
}

export function useToolbarClipboardStoreBridge(): ToolbarClipboardStoreBridge {
  const clipboard = useSpreadsheetStore((state) => state.clipboard);
  const clipboardMode = useSpreadsheetStore((state) => state.clipboardMode);
  const pasteSpecial = useSpreadsheetStore((state) => state.pasteSpecial);

  return {
    hasClipboard: clipboard !== null && clipboardMode !== null,
    pasteSpecial,
  };
}
