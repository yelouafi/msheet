import type {
  SpreadsheetGoToCommand,
  SpreadsheetGoToResult,
} from "@msheet/session";
import {
  session,
  subscribeCurrentSpreadsheetRuntimeInvalidation,
} from "./spreadsheet-runtime";

export interface GoToDialogViewModel {
  namedRangeNames: string[];
  recentTargets: string[];
}

export interface GoToDialogActions {
  dispatchCommand: (command: SpreadsheetGoToCommand) => SpreadsheetGoToResult;
}

export interface GoToDialogModel {
  actions: GoToDialogActions;
  viewModel: GoToDialogViewModel;
}

export function getGoToNamedRangeNames(): string[] {
  const { namedRanges } = session.getDocumentState();

  return Object.values(namedRanges)
    .map((namedRange) => namedRange.name)
    .sort((left, right) => left.localeCompare(right));
}

export function createGoToDialogViewModel(): GoToDialogViewModel {
  const { recentGoToTargets } = session.getState();

  return {
    namedRangeNames: getGoToNamedRangeNames(),
    recentTargets: recentGoToTargets,
  };
}

export function subscribeGoToDialogViewModel(listener: () => void): () => void {
  return subscribeCurrentSpreadsheetRuntimeInvalidation(listener);
}

export const goToDialogActions: GoToDialogActions = {
  dispatchCommand: dispatchGoToCommand,
};

export function createGoToDialogModel(): GoToDialogModel {
  return {
    actions: goToDialogActions,
    viewModel: createGoToDialogViewModel(),
  };
}

export function dispatchGoToCommand(command: SpreadsheetGoToCommand): SpreadsheetGoToResult {
  return session.dispatchGoToCommand(command);
}
