import {
  useCallback,
  useMemo,
} from "react";
import type {
  SpreadsheetPasteSpecialMode,
  SpreadsheetToolbarHistoryClipboardCommand,
  SpreadsheetToolbarHistoryClipboardCommandResult,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export interface ToolbarHistoryClipboardViewModel {
  canFormatPaint: boolean;
  formatPainterActive: boolean;
  hasClipboard: boolean;
  isEditing: boolean;
}

export interface ToolbarHistoryClipboardCommands {
  copyCommand: SpreadsheetToolbarHistoryClipboardCommand;
  createPasteSpecialCommand: (mode: SpreadsheetPasteSpecialMode) => SpreadsheetToolbarHistoryClipboardCommand;
  createPasteTextCommand: (text: string) => SpreadsheetToolbarHistoryClipboardCommand;
  cutCommand: SpreadsheetToolbarHistoryClipboardCommand;
  dispatchCommand: (
    command: SpreadsheetToolbarHistoryClipboardCommand,
  ) => SpreadsheetToolbarHistoryClipboardCommandResult;
  pasteCommand: SpreadsheetToolbarHistoryClipboardCommand;
  redoCommand: SpreadsheetToolbarHistoryClipboardCommand;
  undoCommand: SpreadsheetToolbarHistoryClipboardCommand;
}

export interface ToolbarHistoryClipboardModel {
  commands: ToolbarHistoryClipboardCommands;
  viewModel: ToolbarHistoryClipboardViewModel;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function createToolbarHistoryClipboardViewModel(): ToolbarHistoryClipboardViewModel {
  const { interaction, session } = getSpreadsheetSessionRuntimeBinding();
  const state = session.getState();
  const formatPainter = session.formatPainter.getReadModel();

  return {
    canFormatPaint: formatPainter.enabled,
    formatPainterActive: formatPainter.active
      && interaction.getState().pointerMode === "formatPainter",
    hasClipboard: session.clipboard.getOverlayModel().hasClipboard,
    isEditing: state.editingCell !== null,
  };
}

export function useToolbarHistoryClipboardModel(): ToolbarHistoryClipboardModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    createToolbarHistoryClipboardViewModel,
  );
  const dispatchCommand = useCallback((
    command: SpreadsheetToolbarHistoryClipboardCommand,
  ) => getSession().toolbar.dispatchHistoryClipboardCommand(command), []);
  const commands = useMemo<ToolbarHistoryClipboardCommands>(() => ({
    copyCommand: { kind: "copy" },
    createPasteSpecialCommand: (mode) => ({ kind: "pasteSpecial", mode }),
    createPasteTextCommand: (text) => ({ kind: "pasteText", text }),
    cutCommand: { kind: "cut" },
    dispatchCommand,
    pasteCommand: { kind: "paste" },
    redoCommand: { kind: "redo" },
    undoCommand: { kind: "undo" },
  }), [dispatchCommand]);

  return {
    commands,
    viewModel,
  };
}
