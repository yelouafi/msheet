import type {
  SpreadsheetConditionalFormatPanelFormatSettings as ConditionalFormatPanelFormatSettings,
  SpreadsheetConditionalFormatPanelViewModel as ConditionalFormatPanelViewModel,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export type { ConditionalFormatPanelFormatSettings, ConditionalFormatPanelViewModel };

export interface ConditionalFormatPanelModel {
  viewModel: ConditionalFormatPanelViewModel;
}

function createConditionalFormatPanelViewModel(): ConditionalFormatPanelViewModel {
  return getSpreadsheetSessionRuntimeBinding().session.conditionalFormats.getPanelViewModel();
}

export function useConditionalFormatPanelModel(): ConditionalFormatPanelModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    createConditionalFormatPanelViewModel,
  );

  return {
    viewModel,
  };
}
