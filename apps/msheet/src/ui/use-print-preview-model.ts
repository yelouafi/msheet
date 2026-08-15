import { createSpreadsheetPrintPreviewViewModel } from "@msheet/renderer";
import { useCallback, useMemo, useState } from "react";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";
import { useUiStrings } from "./ui-i18n";
import { useWorkbookIdentity } from "./use-workbook-identity";
import type {
  SpreadsheetPrintCommand,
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
  };
}

export function usePrintPreviewModel() {
  const { t } = useUiStrings();
  const identity = useWorkbookIdentity();
  const [openedAt] = useState(() => new Date());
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
  const dispatchPrintCommand = useCallback((command: SpreadsheetPrintCommand) => (
    getSpreadsheetSessionRuntimeBinding().session.printing.dispatch(command)
  ), []);
  const actions = useMemo(() => ({
    setScope,
    updateActiveSheetSettings,
    dispatchPrintCommand,
  }), [dispatchPrintCommand, setScope, updateActiveSheetSettings]);
  const viewModel = useMemo(() => createSpreadsheetPrintPreviewViewModel(
    model.readModel,
    {
      workbookName: identity.name ?? t("workbook.untitled"),
      now: openedAt,
      locale: model.readModel.locale,
    },
  ), [identity.name, model.readModel, openedAt, t]);
  return { ...model, viewModel, actions };
}
