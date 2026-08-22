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
import type {
  SpreadsheetClipboardPasteResult,
  SpreadsheetTextPasteResult,
} from "./spreadsheet-ui-session";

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

function publishPasteResult(
  result: SpreadsheetClipboardPasteResult | SpreadsheetTextPasteResult,
): boolean {
  if (!result.ok) {
    publishUiFeedback({ code: "pasteFailed", detail: result.error.message });
    return false;
  }
  if ("cancelled" in result && result.cancelled) return false;
  publishUiFeedback({ code: "pasted" });
  return true;
}

function pasteGridContextMenuInternalClipboard(): boolean {
  return publishPasteResult(getSession().clipboard.paste());
}

function pasteGridContextMenuText(text: string): boolean {
  void getSession().clipboard.pasteTextAsync(text)
    .then(publishPasteResult)
    .catch((error: unknown) => publishUiFeedback({
      code: "pasteFailed",
      detail: error instanceof Error ? error.message : String(error),
    }));
  return true;
}

function dispatchGridContextMenuCommand(
  command: GridContextMenuCommand,
  dispatchCommand: GridContextMenuModel["dispatchCommand"],
): boolean {
  if (command.kind === "paste") {
    const state = getGridContextMenuClipboardState();
    if (state.clipboard && state.clipboardMode) {
      return pasteGridContextMenuInternalClipboard();
    } else {
      executePasteCommand({
        clipboard: state.clipboard,
        clipboardMode: state.clipboardMode,
        paste: pasteGridContextMenuInternalClipboard,
        pasteText: pasteGridContextMenuText,
      });
      return true;
    }
  }

  if (command.kind === "pasteSpecial") {
    const state = getGridContextMenuClipboardState();
    if (state.clipboard && state.clipboardMode) {
      return publishPasteResult(getSession().clipboard.pasteSpecial(command.mode));
    }
    return false;
  }

  const handled = dispatchCommand(command);

  switch (command.kind) {
    case "copy":
    case "cut":
      if (handled) {
        writeTextToBrowserClipboard(getGridContextMenuClipboardText());
        publishUiFeedback({ code: command.kind === "copy" ? "copied" : "cut" });
      }
      return handled;
    default:
      return handled;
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
