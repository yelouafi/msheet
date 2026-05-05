import { useMemo } from "react";
import { getGridClipboardMimeType } from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { SpreadsheetClipboardPayload } from "./spreadsheet-ui-session";

export interface ClipboardSelectionData {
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

export function useGridClipboardCopyStoreBridge() {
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
    }),
    [],
  );
}
