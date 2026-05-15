import { useMemo } from "react";
import {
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
  GridContextMenuModel,
} from "./grid-context-menu-types";

function dispatchGridContextMenuCommand(
  command: GridContextMenuCommand,
  dispatchCommand: GridContextMenuModel["dispatchCommand"],
): void {
  const handled = dispatchCommand(command);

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

export function useGridContextMenuActions(
  model: GridContextMenuModel | null,
): GridContextMenuActions {
  return useMemo(
    () => ({
      dispatchCommand: (command) => dispatchGridContextMenuCommand(
        command,
        model?.dispatchCommand ?? (() => false),
      ),
    }),
    [model?.dispatchCommand],
  );
}
