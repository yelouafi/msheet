import type {
  SpreadsheetGoToResult,
  SpreadsheetGoToSpecialKind,
  SpreadsheetGoToSpecialOptions,
} from "@msheet/session";
import { interaction, session } from "./spreadsheet-runtime";

export interface GoToDialogViewModel {
  namedRangeNames: string[];
  recentTargets: string[];
}

export interface GoToDialogActions {
  goTo: (target: string) => SpreadsheetGoToResult;
  goToSpecial: (
    kind: SpreadsheetGoToSpecialKind,
    options?: SpreadsheetGoToSpecialOptions,
  ) => SpreadsheetGoToResult;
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

export function goTo(target: string): SpreadsheetGoToResult {
  const result = session.goTo(target);
  if (result.ok) {
    interaction.focusGrid();
    session.dismissClipboardOverlay();
  }
  return result;
}

export const goToDialogActions: GoToDialogActions = {
  goTo,
  goToSpecial,
};

export function createGoToDialogModel(): GoToDialogModel {
  return {
    actions: goToDialogActions,
    viewModel: createGoToDialogViewModel(),
  };
}

export function goToSpecial(
  kind: SpreadsheetGoToSpecialKind,
  options?: SpreadsheetGoToSpecialOptions,
): SpreadsheetGoToResult {
  const result = session.goToSpecial(kind, options);
  if (result.ok) {
    interaction.focusGrid();
    session.dismissClipboardOverlay();
  }
  return result;
}
