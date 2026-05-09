import { useCallback } from "react";
import { useGridCommandStoreBridge } from "./use-grid-command-store-bridge";
import { useGridFocusReturn } from "./use-grid-focus-return";

export function useToolbarClipboardCommands(): {
  onCopy: () => void;
  onCut: () => void;
  onPaste: () => void;
} {
  const commands = useGridCommandStoreBridge();
  const returnFocusToGrid = useGridFocusReturn();

  const onCopy = useCallback(() => {
    commands.copy();
    returnFocusToGrid();
  }, [commands, returnFocusToGrid]);

  const onCut = useCallback(() => {
    commands.cut();
    returnFocusToGrid();
  }, [commands, returnFocusToGrid]);

  const onPaste = useCallback(() => {
    commands.paste();
    returnFocusToGrid();
  }, [commands, returnFocusToGrid]);

  return { onCopy, onCut, onPaste };
}
