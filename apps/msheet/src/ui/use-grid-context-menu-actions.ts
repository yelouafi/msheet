import { useMemo } from "react";
import {
  getSpreadsheetSessionRuntimeBinding,
} from "../store/spreadsheet-session-runtime-binding";
import {
  executePasteCommand,
  writeTextToBrowserClipboard,
} from "./clipboard-commands";
import type {
  GridContextMenuActions,
  GridContextMenuCommand,
  GridContextMenuModel,
} from "./grid-context-menu-types";

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function getGridContextMenuClipboardText(): string {
  return getSession().copySelectionAsTSV();
}

function getGridContextMenuClipboardState(): {
  clipboard: unknown;
  clipboardMode: "copy" | "cut" | null;
} {
  const state = getSession().getState();

  return {
    clipboard: state.clipboard,
    clipboardMode: state.clipboardMode,
  };
}

function pasteGridContextMenuInternalClipboard(): void {
  getSession().dispatchToolbarHistoryClipboardCommand({ kind: "paste" });
}

function pasteGridContextMenuText(text: string): void {
  getSession().dispatchToolbarHistoryClipboardCommand({ kind: "pasteText", text });
}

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
