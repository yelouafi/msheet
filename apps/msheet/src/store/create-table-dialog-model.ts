import type {
  SpreadsheetCreateTableCommand,
  SpreadsheetCreateTableResult,
} from "@msheet/session";
import {
  session,
  subscribeCurrentSpreadsheetRuntimeInvalidation,
} from "./spreadsheet-runtime";

export interface CreateTableDialogViewModel {
  initialRangeLabel: string;
}

export interface CreateTableDialogActions {
  dispatchCommand: (command: SpreadsheetCreateTableCommand) => SpreadsheetCreateTableResult;
}

export interface CreateTableDialogModel {
  actions: CreateTableDialogActions;
  viewModel: CreateTableDialogViewModel;
}

export function getCreateTableRangeLabel(): string {
  return session.getCreateTableRangeLabel();
}

export function createCreateTableDialogViewModel(): CreateTableDialogViewModel {
  return {
    initialRangeLabel: getCreateTableRangeLabel(),
  };
}

export function subscribeCreateTableDialogViewModel(listener: () => void): () => void {
  return subscribeCurrentSpreadsheetRuntimeInvalidation(listener);
}

export function dispatchCreateTableCommand(
  command: SpreadsheetCreateTableCommand,
): SpreadsheetCreateTableResult {
  return session.dispatchCreateTableCommand(command);
}

export const createTableDialogActions: CreateTableDialogActions = {
  dispatchCommand: dispatchCreateTableCommand,
};

export function createCreateTableDialogModel(): CreateTableDialogModel {
  return {
    actions: createTableDialogActions,
    viewModel: createCreateTableDialogViewModel(),
  };
}
