import { useMemo } from "react";
import {
  getSpreadsheetSessionRuntimeBinding,
} from "../store/spreadsheet-session-runtime-binding";
import {
  executePasteCommand,
  writeTextToBrowserClipboard,
} from "./clipboard-commands";
import type {
  GridContextMenuCommandRegistry,
  GridContextMenuCommand,
  GridContextMenuModel,
} from "./grid-context-menu-types";
import { publishUiFeedback } from "../ui-feedback";

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function getGridContextMenuClipboardText(): string {
  return getSession().clipboard.copySelectionAsTSV();
}

function getGridContextMenuClipboardState(): {
  clipboard: unknown;
  clipboardMode: "copy" | "cut" | null;
} {
  const overlay = getSession().clipboard.getOverlayModel();

  return {
    clipboard: overlay.hasClipboard,
    clipboardMode: overlay.mode,
  };
}

function pasteGridContextMenuInternalClipboard(): void {
  getSession().clipboard.paste();
}

function pasteGridContextMenuText(text: string): void {
  getSession().clipboard.pasteText(text);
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
        publishUiFeedback({ code: command.kind === "copy" ? "copied" : "cut" });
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
      publishUiFeedback({ code: "pasted" });
      return;
    default:
      return;
  }
}

export function useGridContextMenuCommandRegistry(
  model: GridContextMenuModel | null,
): GridContextMenuCommandRegistry {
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
