import type {
  SpreadsheetFindDialogCommand,
  SpreadsheetFindDialogCommandResult,
} from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export interface FindDialogActions {
  dispatchCommand: <T extends SpreadsheetFindDialogCommand>(
    command: T,
  ) => SpreadsheetFindDialogCommandResult<T>;
}

export interface FindDialogModel {
  actions: FindDialogActions;
}

export function dispatchFindDialogCommand<T extends SpreadsheetFindDialogCommand>(
  command: T,
): SpreadsheetFindDialogCommandResult<T> {
  return session.dispatchFindDialogCommand(command);
}

export const findDialogActions: FindDialogActions = {
  dispatchCommand: dispatchFindDialogCommand,
};

export function createFindDialogModel(): FindDialogModel {
  return {
    actions: findDialogActions,
  };
}
