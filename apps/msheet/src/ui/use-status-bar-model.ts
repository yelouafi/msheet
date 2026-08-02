import type { SpreadsheetStatusBarReadModel } from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";

function getStatusBarReadModel(): SpreadsheetStatusBarReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.statusBar.getReadModel();
}

export function useStatusBarModel(): SpreadsheetStatusBarReadModel {
  return useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getStatusBarReadModel,
  );
}
