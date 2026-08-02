import type { SpreadsheetStatusBarReadModel } from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";

export interface StatusBarUiModel extends SpreadsheetStatusBarReadModel {
  locale: string;
}

function getStatusBarReadModel(): StatusBarUiModel {
  const { session } = getSpreadsheetSessionRuntimeBinding();
  return {
    ...session.statusBar.getReadModel(),
    locale: session.toolbar.getSettings().locale,
  };
}

export function useStatusBarModel(): StatusBarUiModel {
  return useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getStatusBarReadModel,
  );
}
