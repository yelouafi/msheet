import {
  useMemo,
} from "react";
import type {
  ToolbarHistoryClipboardActions,
  ToolbarHistoryClipboardModel,
} from "../store/toolbar-history-clipboard-model";
import {
  createToolbarHistoryClipboardViewModel,
  subscribeToolbarHistoryClipboardViewModel,
  toolbarHistoryClipboardActions,
} from "../store/toolbar-history-clipboard-model";
import {
  readTextFromBrowserClipboard,
  writeTextToBrowserClipboard,
} from "./clipboard-commands";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";
import { useGridFocusReturn } from "./use-grid-focus-return";

export type ToolbarHistoryClipboardStoreBridge = ToolbarHistoryClipboardModel;

export function useToolbarHistoryClipboardStoreBridge(): ToolbarHistoryClipboardStoreBridge {
  const returnFocusToGrid = useGridFocusReturn();
  const viewModel = useFocusedExternalModel(
    subscribeToolbarHistoryClipboardViewModel,
    createToolbarHistoryClipboardViewModel,
  );
  const actions = useMemo<ToolbarHistoryClipboardActions>(() => ({
    ...toolbarHistoryClipboardActions,
    copy: () => {
      const text = toolbarHistoryClipboardActions.copy();
      writeTextToBrowserClipboard(text);
      returnFocusToGrid();
      return text;
    },
    cut: () => {
      const text = toolbarHistoryClipboardActions.cut();
      writeTextToBrowserClipboard(text);
      returnFocusToGrid();
      return text;
    },
    paste: () => {
      if (viewModel.hasClipboard) {
        toolbarHistoryClipboardActions.paste();
      } else {
        readTextFromBrowserClipboard((text) => {
          toolbarHistoryClipboardActions.paste(text);
        });
      }
      returnFocusToGrid();
    },
    pasteSpecial: (mode) => {
      toolbarHistoryClipboardActions.pasteSpecial(mode);
      returnFocusToGrid();
    },
    redo: () => {
      toolbarHistoryClipboardActions.redo();
      returnFocusToGrid();
    },
    undo: () => {
      toolbarHistoryClipboardActions.undo();
      returnFocusToGrid();
    },
  }), [
    returnFocusToGrid,
    viewModel.hasClipboard,
  ]);

  return {
    actions,
    viewModel,
  };
}
