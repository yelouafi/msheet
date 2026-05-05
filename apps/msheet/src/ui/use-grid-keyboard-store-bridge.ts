import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

interface GridKeyInput {
  key: string;
  shift: boolean;
  meta: boolean;
  ctrl: boolean;
  alt: boolean;
}

export function useGridKeyboardStoreBridge() {
  return useMemo(
    () => ({
      handleGridKey: (input: GridKeyInput): boolean => (
        useSpreadsheetStore.getState().handleGridKey(input)
      ),
    }),
    [],
  );
}
