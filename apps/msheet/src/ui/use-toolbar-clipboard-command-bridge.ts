import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  executeCopyCommand,
  executeCutCommand,
  executePasteCommand,
} from "./clipboard-commands";

export function useToolbarClipboardCommandBridge(): {
  copy: () => void;
  cut: () => void;
  paste: () => void;
} {
  return useMemo(
    () => ({
      copy: () => executeCopyCommand(useSpreadsheetStore.getState()),
      cut: () => executeCutCommand(useSpreadsheetStore.getState()),
      paste: () => executePasteCommand(useSpreadsheetStore.getState()),
    }),
    [],
  );
}
