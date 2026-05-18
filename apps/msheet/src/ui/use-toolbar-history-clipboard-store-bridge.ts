import type {
  ToolbarHistoryClipboardActions,
  ToolbarHistoryClipboardModel,
} from "../store/toolbar-history-clipboard-model";
import { createToolbarHistoryClipboardModel } from "../store/toolbar-history-clipboard-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  readTextFromBrowserClipboard,
  writeTextToBrowserClipboard,
} from "./clipboard-commands";
import { useGridFocusReturn } from "./use-grid-focus-return";

export type ToolbarHistoryClipboardStoreBridge = ToolbarHistoryClipboardModel;

export function useToolbarHistoryClipboardStoreBridge(): ToolbarHistoryClipboardStoreBridge {
  useSpreadsheetStore();

  const returnFocusToGrid = useGridFocusReturn();
  const model = createToolbarHistoryClipboardModel();
  const actions: ToolbarHistoryClipboardActions = {
    ...model.actions,
    copy: () => {
      const text = model.actions.copy();
      writeTextToBrowserClipboard(text);
      returnFocusToGrid();
      return text;
    },
    cut: () => {
      const text = model.actions.cut();
      writeTextToBrowserClipboard(text);
      returnFocusToGrid();
      return text;
    },
    paste: () => {
      if (model.viewModel.hasClipboard) {
        model.actions.paste();
      } else {
        readTextFromBrowserClipboard((text) => {
          model.actions.paste(text);
        });
      }
      returnFocusToGrid();
    },
    pasteSpecial: (mode) => {
      model.actions.pasteSpecial(mode);
      returnFocusToGrid();
    },
    redo: () => {
      model.actions.redo();
      returnFocusToGrid();
    },
    undo: () => {
      model.actions.undo();
      returnFocusToGrid();
    },
  };

  return {
    actions,
    viewModel: model.viewModel,
  };
}
