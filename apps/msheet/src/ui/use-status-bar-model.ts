import type {StatusBarUiModel} from "./StatusBarContent";
export type {StatusBarUiModel} from "./StatusBarContent";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";

function getStatusBarReadModel(): StatusBarUiModel {
  const { session } = getSpreadsheetSessionRuntimeBinding();
  const settings = session.toolbar.getSettings();
  return {
    ...session.statusBar.getReadModel(),
    dateOrderPreference: settings.dateOrderPreference,
    decimalSeparator: settings.decimalSeparator,
    functionLanguage: settings.functionLanguage,
    locale: settings.locale,
    thousandsSeparator: settings.thousandsSeparator,
  };
}

export function useStatusBarModel(): StatusBarUiModel {
  return useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getStatusBarReadModel,
  );
}
