import { useCallback, useMemo } from "react";
import type {
  SpreadsheetToolbarCommand,
  SpreadsheetToolbarCommandResult,
  SpreadsheetTextPasteResult,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
} from "../store/spreadsheet-session-runtime-binding";
import {
  readTextFromBrowserClipboard,
  writeTextToBrowserClipboard,
} from "./clipboard-commands";
import { publishUiFeedback } from "../ui-feedback";
import { useGridFocusReturn } from "./use-grid-focus-return";
import {
  useToolbarActionsModel,
  type ToolbarActionsModel,
  type ToolbarSettingsModel,
} from "./use-toolbar-actions-model";
import {
  getToolbarCommandFormattingViewModelKey,
  useToolbarFormattingModel,
  type ToolbarFormattingModel,
} from "./use-toolbar-formatting-model";
import {
  useToolbarHistoryClipboardModel,
  type ToolbarHistoryClipboardViewModel,
} from "./use-toolbar-history-clipboard-model";

export interface SpreadsheetToolbarCommandRegistry {
  actions: ToolbarActionsModel;
  dispatchCommand: (command: SpreadsheetToolbarCommand) => SpreadsheetToolbarCommandResult;
  formatting: ToolbarFormattingModel;
  historyClipboard: ToolbarHistoryClipboardViewModel;
  settings: ToolbarSettingsModel;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function getHandled(result: SpreadsheetToolbarCommandResult): boolean {
  return typeof result === "boolean" ? result : result.handled;
}

function getWriteResult(result: SpreadsheetToolbarCommandResult) {
  return typeof result === "boolean" ? undefined : result.writeResult;
}

function publishPasteResult(result: SpreadsheetToolbarCommandResult): void {
  const writeResult = getWriteResult(result);
  if (writeResult && !writeResult.ok) {
    publishUiFeedback({ code: "pasteFailed", detail: writeResult.error.message });
  }
}

function publishAsyncTextPasteResult(result: SpreadsheetTextPasteResult): void {
  if (!result.ok) {
    publishUiFeedback({ code: "pasteFailed", detail: result.error.message });
    return;
  }
  if (result.cancelled) return;
  publishUiFeedback({ code: "pasted" });
}

function shouldReturnFocus(command: SpreadsheetToolbarCommand): boolean {
  switch (command.kind) {
    case "rememberCustomColor":
    case "setNextBorderColor":
    case "setNextBorderLineStyle":
    case "setNextBorderWidth":
    case "setToolbarSettings":
      return false;
    default:
      return true;
  }
}

export function useSpreadsheetToolbarCommandRegistry(): SpreadsheetToolbarCommandRegistry {
  const returnFocusToGrid = useGridFocusReturn();
  const sourceActions = useToolbarActionsModel();
  const sourceFormatting = useToolbarFormattingModel(
    getToolbarCommandFormattingViewModelKey,
  );
  const sourceHistoryClipboard = useToolbarHistoryClipboardModel();

  const dispatchCommand = useCallback((
    command: SpreadsheetToolbarCommand,
  ): SpreadsheetToolbarCommandResult => {
    const result = getSession().toolbar.dispatch(command);
    const handled = getHandled(result);
    const writeResult = getWriteResult(result);

    if ((command.kind === "copy" || command.kind === "cut") && typeof result !== "boolean") {
      if ("clipboardText" in result && result.clipboardText !== undefined) {
        writeTextToBrowserClipboard(result.clipboardText);
        publishUiFeedback({ code: command.kind === "copy" ? "copied" : "cut" });
      }
    }

    if (command.kind === "paste" && !handled && !writeResult) {
      readTextFromBrowserClipboard((text) => {
        void getSession().clipboard.pasteTextAsync(text)
          .then(publishAsyncTextPasteResult)
          .catch((error: unknown) => publishUiFeedback({
            code: "pasteFailed",
            detail: error instanceof Error ? error.message : String(error),
          }));
      });
      returnFocusToGrid();
      return result;
    }

    if (command.kind === "paste" || command.kind === "pasteSpecial" || command.kind === "pasteText") {
      publishPasteResult(result);
    }

    if (
      handled
      && (command.kind === "paste" || command.kind === "pasteSpecial" || command.kind === "pasteText")
    ) {
      publishUiFeedback({ code: "pasted" });
    }
    if (handled && shouldReturnFocus(command)) returnFocusToGrid();
    return result;
  }, [returnFocusToGrid]);

  const actions = useMemo<ToolbarActionsModel>(() => ({
    viewModel: sourceActions.viewModel,
    actions: {
      clear: {
        dispatchCommand: (command) => getHandled(dispatchCommand(command)),
      },
      filter: {
        dispatchCommand: (command) => getHandled(dispatchCommand(command)),
      },
      freeze: {
        dispatchCommand: (command) => getHandled(dispatchCommand(command)),
      },
      gridlines: {
        dispatchCommand: (command) => getHandled(dispatchCommand(command)),
      },
      merge: {
        dispatchCommand: (command) => getHandled(dispatchCommand(command)),
      },
      settings: {
        createSetSettingsCommand: sourceActions.actions.settings.createSetSettingsCommand,
        dispatchCommand: (command) => getHandled(dispatchCommand(command)),
        setDisplayLanguage: sourceActions.actions.settings.setDisplayLanguage,
      },
      table: {
        dispatchCommand: (command) => getHandled(dispatchCommand(command)),
      },
    },
  }), [dispatchCommand, sourceActions.actions.settings, sourceActions.viewModel]);

  const formatting = useMemo<ToolbarFormattingModel>(() => ({
    viewModel: sourceFormatting.viewModel,
    actions: {
      border: {
        dispatchCommand: (command) => getHandled(dispatchCommand(command)),
      },
      formatting: {
        createRememberCustomColorCommand:
          sourceFormatting.actions.formatting.createRememberCustomColorCommand,
        dispatchCustomColorCommand: (command) => getHandled(dispatchCommand(command)),
        dispatchCommand: (command) => getHandled(dispatchCommand(command)),
      },
    },
  }), [
    dispatchCommand,
    sourceFormatting.actions.formatting.createRememberCustomColorCommand,
    sourceFormatting.viewModel,
  ]);

  const settings: ToolbarSettingsModel = {
    ...actions.viewModel.settings,
    ...actions.actions.settings,
  };

  return {
    actions,
    dispatchCommand,
    formatting,
    historyClipboard: sourceHistoryClipboard.viewModel,
    settings,
  };
}
