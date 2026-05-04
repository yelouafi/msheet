import { useCallback } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { executeCopyCommand, executeCutCommand, executePasteCommand } from "./clipboard-commands";

export function useToolbarClipboardCommands(): {
  onCopy: () => void;
  onCut: () => void;
  onPaste: () => void;
} {
  const onCopy = useCallback(() => {
    executeCopyCommand(useSpreadsheetStore.getState());
  }, []);

  const onCut = useCallback(() => {
    executeCutCommand(useSpreadsheetStore.getState());
  }, []);

  const onPaste = useCallback(() => {
    executePasteCommand(useSpreadsheetStore.getState());
  }, []);

  return { onCopy, onCut, onPaste };
}
