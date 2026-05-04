import { useMemo } from "react";
import { getGridClipboardMimeType } from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { SpreadsheetClipboardPayload } from "./spreadsheet-ui-session";

interface GridKeyInput {
  key: string;
  shift: boolean;
  meta: boolean;
  ctrl: boolean;
  alt: boolean;
}

interface ClipboardSelectionData {
  payload: SpreadsheetClipboardPayload | null;
  text: string;
}

function getClipboardSelectionData(): ClipboardSelectionData {
  const state = useSpreadsheetStore.getState();
  return {
    payload: state.getClipboardPayload(),
    text: state.copySelectionAsTSV(),
  };
}

export function useGridKeyboardClipboardStoreBridge() {
  return useMemo(
    () => ({
      clipboardMimeType: getGridClipboardMimeType(),
      copySelectionForClipboard: (): ClipboardSelectionData | null => {
        const state = useSpreadsheetStore.getState();
        if (state.editingCell) return null;

        state.copy();
        return getClipboardSelectionData();
      },
      cutSelectionForClipboard: (): ClipboardSelectionData | null => {
        const state = useSpreadsheetStore.getState();
        if (state.editingCell) return null;

        state.cut();
        return getClipboardSelectionData();
      },
      handleGridKey: (input: GridKeyInput): boolean => (
        useSpreadsheetStore.getState().handleGridKey(input)
      ),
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
