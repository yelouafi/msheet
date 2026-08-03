import type {
  SpreadsheetSettings,
  SpreadsheetStatusBarReadModel,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";

export interface StatusBarUiModel extends SpreadsheetStatusBarReadModel,
  Pick<
    SpreadsheetSettings,
    | "dateOrderPreference"
    | "decimalSeparator"
    | "functionLanguage"
    | "locale"
    | "thousandsSeparator"
  > {}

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
