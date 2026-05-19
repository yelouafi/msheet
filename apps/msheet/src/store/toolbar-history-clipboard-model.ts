import type { SpreadsheetPasteSpecialMode } from "@msheet/session";
import {
  copy,
  copySelectionAsTSV,
  cut,
  getClipboardState,
  paste,
  pasteSpecial,
  pasteText,
} from "./clipboard-model";
import {
  session,
  subscribeCurrentSpreadsheetRuntimeInvalidation,
} from "./spreadsheet-runtime";

export interface ToolbarHistoryClipboardViewModel {
  hasClipboard: boolean;
  isEditing: boolean;
}

export interface ToolbarHistoryClipboardActions {
  copy: () => string;
  cut: () => string;
  paste: (externalText?: string) => void;
  pasteSpecial: (mode: SpreadsheetPasteSpecialMode) => void;
  redo: () => void;
  undo: () => void;
}

export interface ToolbarHistoryClipboardModel {
  actions: ToolbarHistoryClipboardActions;
  viewModel: ToolbarHistoryClipboardViewModel;
}

export function createToolbarHistoryClipboardViewModel(): ToolbarHistoryClipboardViewModel {
  const state = session.getState();

  return {
    hasClipboard: state.clipboard !== null && state.clipboardMode !== null,
    isEditing: state.editingCell !== null,
  };
}

export function subscribeToolbarHistoryClipboardViewModel(listener: () => void): () => void {
  return subscribeCurrentSpreadsheetRuntimeInvalidation(listener);
}

function copyForExternalClipboard(): string {
  copy();
  return copySelectionAsTSV();
}

function cutForExternalClipboard(): string {
  cut();
  return copySelectionAsTSV();
}

function pasteFromToolbar(externalText?: string): void {
  const clipboardState = getClipboardState();
  if (clipboardState.clipboard && clipboardState.clipboardMode) {
    paste();
    return;
  }

  if (externalText) {
    pasteText(externalText);
  }
}

export function undo(): void {
  session.undo();
}

export function redo(): void {
  session.redo();
}

export const toolbarHistoryClipboardActions: ToolbarHistoryClipboardActions = {
  copy: copyForExternalClipboard,
  cut: cutForExternalClipboard,
  paste: pasteFromToolbar,
  pasteSpecial,
  redo,
  undo,
};

export function createToolbarHistoryClipboardModel(): ToolbarHistoryClipboardModel {
  return {
    actions: toolbarHistoryClipboardActions,
    viewModel: createToolbarHistoryClipboardViewModel(),
  };
}
