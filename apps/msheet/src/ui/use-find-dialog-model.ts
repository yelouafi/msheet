import {
  useCallback,
  useMemo,
} from "react";
import type {
  WorkbookFindCommand,
  WorkbookFindCommandResult,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
} from "../store/spreadsheet-session-runtime-binding";

export interface FindDialogActions {
  dispatchCommand: <T extends WorkbookFindCommand>(
    command: T,
  ) => Promise<WorkbookFindCommandResult<T>>;
}

export interface FindDialogModel {
  actions: FindDialogActions;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

export function useFindDialogModel(): FindDialogModel {
  const dispatchCommand = useCallback(async <T extends WorkbookFindCommand>(
    command: T,
  ): Promise<WorkbookFindCommandResult<T>> => {
    const session = getSession();
    if (command.kind === "findAll") {
      const matches = session.find.findAll(command.options);
      return (command.options.query === "" ? {ok: false, code: "empty"} : {ok: true, matches}) as WorkbookFindCommandResult<T>;
    }
    if (command.kind === "replaceMatch" || command.kind === "replaceNext") {
      const result = command.kind === "replaceMatch" ? session.find.replaceMatch(command.match, command.options) : session.find.replaceNext(command.options);
      if (!result.ok) return result as WorkbookFindCommandResult<T>;
      const next = session.find.findNext({...command.options, lookIn: "formulas"});
      return {...result, nextMatch: next.ok ? next.match : undefined} as WorkbookFindCommandResult<T>;
    }
    const result = command.kind === "findNext" ? session.find.findNext(command.options)
      : command.kind === "replaceAll" ? session.find.replaceAll(command.options) : session.find.selectMatch(command.match);
    return result as WorkbookFindCommandResult<T>;
  }, []);
  const actions = useMemo<FindDialogActions>(() => ({
    dispatchCommand,
  }), [dispatchCommand]);

  return {
    actions,
  };
}
