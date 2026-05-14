import { useMemo } from "react";
import {
  executeGridContextMenuCommand,
  getGridContextMenuClipboardState,
  getGridContextMenuClipboardText,
  pasteGridContextMenuInternalClipboard,
  pasteGridContextMenuText,
} from "../store/grid-context-menu-command";
import {
  executePasteCommand,
  writeTextToBrowserClipboard,
} from "./clipboard-commands";
import type {
  GridContextMenuActions,
  GridContextMenuCommand,
} from "./grid-context-menu-types";

function dispatchGridContextMenuCommand(command: GridContextMenuCommand): void {
  const handled = executeGridContextMenuCommand(command);

  switch (command.kind) {
    case "copy":
    case "cut":
      if (handled) {
        writeTextToBrowserClipboard(getGridContextMenuClipboardText());
      }
      return;
    case "paste":
      if (!handled) {
        const state = getGridContextMenuClipboardState();
        executePasteCommand({
          clipboard: state.clipboard,
          clipboardMode: state.clipboardMode,
          paste: pasteGridContextMenuInternalClipboard,
          pasteText: pasteGridContextMenuText,
        });
      }
      return;
    default:
      return;
  }
}

export function useGridContextMenuActions(): GridContextMenuActions {
  return useMemo(
    () => ({
      dispatchCommand: dispatchGridContextMenuCommand,
    }),
    [],
  );
}
