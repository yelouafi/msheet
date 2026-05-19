import {
  useMemo,
} from "react";
import type { SpreadsheetPasteSpecialMode } from "./spreadsheet-ui-session";
import {
  readTextFromBrowserClipboard,
  writeTextToBrowserClipboard,
} from "./clipboard-commands";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";
import { useGridFocusReturn } from "./use-grid-focus-return";

export interface ToolbarHistoryClipboardViewModel {
  hasClipboard: boolean;
  isEditing: boolean;
}

export interface ToolbarHistoryClipboardActions {
  copy: () => string;
  cut: () => string;
  paste: () => void;
  pasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
  redo: () => void;
  undo: () => void;
}

export interface ToolbarHistoryClipboardModel {
  actions: ToolbarHistoryClipboardActions;
  viewModel: ToolbarHistoryClipboardViewModel;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function createToolbarHistoryClipboardViewModel(): ToolbarHistoryClipboardViewModel {
  const state = getSession().getState();

  return {
    hasClipboard: state.clipboard !== null && state.clipboardMode !== null,
    isEditing: state.editingCell !== null,
  };
}

function copyForExternalClipboard(): string {
  const session = getSession();
  session.copy();
  return session.copySelectionAsTSV();
}

function cutForExternalClipboard(): string {
  const session = getSession();
  session.cut();
  return session.copySelectionAsTSV();
}

function pasteFromToolbar(externalText?: string): void {
  const session = getSession();
  const state = session.getState();

  if (state.clipboard && state.clipboardMode) {
    session.paste();
    return;
  }

  if (externalText) {
    session.pasteText(externalText);
  }
}

export function useToolbarHistoryClipboardModel(): ToolbarHistoryClipboardModel {
  const returnFocusToGrid = useGridFocusReturn();
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    createToolbarHistoryClipboardViewModel,
  );
  const actions = useMemo<ToolbarHistoryClipboardActions>(() => ({
    copy: () => {
      const text = copyForExternalClipboard();
      writeTextToBrowserClipboard(text);
      returnFocusToGrid();
      return text;
    },
    cut: () => {
      const text = cutForExternalClipboard();
      writeTextToBrowserClipboard(text);
      returnFocusToGrid();
      return text;
    },
    paste: () => {
      if (viewModel.hasClipboard) {
        pasteFromToolbar();
      } else {
        readTextFromBrowserClipboard((text) => {
          pasteFromToolbar(text);
        });
      }
      returnFocusToGrid();
    },
    pasteSpecial: (mode) => {
      getSession().pasteSpecial(mode);
      returnFocusToGrid();
    },
    redo: () => {
      getSession().redo();
      returnFocusToGrid();
    },
    undo: () => {
      getSession().undo();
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
