import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { SpreadsheetClipboardPayload } from "./spreadsheet-ui-session";

export function useGridClipboardPasteStoreBridge() {
  return useMemo(
    () => ({
      pasteFromClipboardPayload: (payload: SpreadsheetClipboardPayload): boolean => {
        const state = useSpreadsheetStore.getState();
        if (state.editingCell) return false;

        state.pasteClipboardPayload(payload);
        return true;
      },
      pasteFromInternalClipboard: (): boolean => {
        const state = useSpreadsheetStore.getState();
        if (state.editingCell) return false;

        state.paste();
        return true;
      },
      pasteText: (text: string): boolean => {
        const state = useSpreadsheetStore.getState();
        if (state.editingCell) return false;

        state.pasteText(text);
        return true;
      },
    }),
    [],
  );
}
