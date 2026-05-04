import { useCallback } from "react";
import { useGridCommandStoreBridge } from "./use-grid-command-store-bridge";

export function useToolbarClipboardCommands(): {
  onCopy: () => void;
  onCut: () => void;
  onPaste: () => void;
} {
  const commands = useGridCommandStoreBridge();

  const onCopy = useCallback(() => {
    commands.copy();
  }, [commands]);

  const onCut = useCallback(() => {
    commands.cut();
  }, [commands]);

  const onPaste = useCallback(() => {
    commands.paste();
  }, [commands]);

  return { onCopy, onCut, onPaste };
}
