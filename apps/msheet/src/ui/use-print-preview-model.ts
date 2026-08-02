import { createSpreadsheetPrintPreviewViewModel } from "@msheet/renderer";
import { useCallback, useMemo } from "react";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";
import type {
  SpreadsheetPrintScope,
  WorksheetPrintSettings,
} from "./spreadsheet-ui-session";

function getPrintPreviewModel() {
  const { session } = getSpreadsheetSessionRuntimeBinding();
  const readModel = session.printing.getReadModel();
  const activeSheetId = session.getState().activeSheetId;
  return {
    activeSettings: readModel.sheets.find((sheet) => sheet.sheetId === activeSheetId)?.settings
      ?? readModel.sheets[0]?.settings,
    readModel,
    viewModel: createSpreadsheetPrintPreviewViewModel(readModel),
  };
}

export function usePrintPreviewModel() {
  const model = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getPrintPreviewModel,
  );
  const setScope = useCallback((scope: SpreadsheetPrintScope) => (
    getSpreadsheetSessionRuntimeBinding().session.printing.dispatch({
      kind: "setPrintScope",
      scope,
    })
  ), []);
  const updateActiveSheetSettings = useCallback((settings: Partial<WorksheetPrintSettings>) => (
    getSpreadsheetSessionRuntimeBinding().session.printing.dispatch({
      kind: "setActiveSheetPrintSettings",
      settings,
    })
  ), []);
  const actions = useMemo(() => ({
    setScope,
    updateActiveSheetSettings,
  }), [setScope, updateActiveSheetSettings]);
  return { ...model, actions };
}
