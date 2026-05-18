import type { SpreadsheetCreateTableResult } from "@msheet/session";
import { interaction, session } from "./spreadsheet-runtime";

export interface CreateTableDialogViewModel {
  initialRangeLabel: string;
}

export interface CreateTableDialogActions {
  createTableFromReference: (
    reference: string,
    hasHeaders: boolean,
  ) => SpreadsheetCreateTableResult;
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

export function createTableFromReference(
  reference: string,
  hasHeaders: boolean,
): SpreadsheetCreateTableResult {
  const result = session.createTableFromReference(reference, { hasHeaders });
  if (result.ok) {
    interaction.focusGrid();
    session.dismissClipboardOverlay();
  }
  return result;
}

export const createTableDialogActions: CreateTableDialogActions = {
  createTableFromReference,
};

export function createCreateTableDialogModel(): CreateTableDialogModel {
  return {
    actions: createTableDialogActions,
    viewModel: createCreateTableDialogViewModel(),
  };
}
