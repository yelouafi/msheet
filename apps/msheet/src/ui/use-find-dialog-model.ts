import {
  useCallback,
  useMemo,
} from "react";
import type {
  SpreadsheetFindDialogCommand,
  SpreadsheetFindDialogCommandResult,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
} from "../store/spreadsheet-session-runtime-binding";

export interface FindDialogActions {
  dispatchCommand: <T extends SpreadsheetFindDialogCommand>(
    command: T,
  ) => SpreadsheetFindDialogCommandResult<T>;
}

export interface FindDialogModel {
  actions: FindDialogActions;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

export function useFindDialogModel(): FindDialogModel {
  const dispatchCommand = useCallback(<T extends SpreadsheetFindDialogCommand>(
    command: T,
  ) => getSession().dispatchFindDialogCommand(command), []);
  const actions = useMemo<FindDialogActions>(() => ({
    dispatchCommand,
  }), [dispatchCommand]);

  return {
    actions,
  };
}
