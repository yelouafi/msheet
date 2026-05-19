import type {
  SpreadsheetConditionalFormatPanelFormatSettings as ConditionalFormatPanelFormatSettings,
  SpreadsheetConditionalFormatPanelViewModel as ConditionalFormatPanelViewModel,
} from "@msheet/session";
import {
  session,
  subscribeCurrentSpreadsheetRuntimeInvalidation,
} from "./spreadsheet-runtime";

export type { ConditionalFormatPanelFormatSettings, ConditionalFormatPanelViewModel };

export interface ConditionalFormatPanelModel {
  viewModel: ConditionalFormatPanelViewModel;
}

export function createConditionalFormatPanelViewModel(): ConditionalFormatPanelViewModel {
  return session.getConditionalFormatPanelViewModel();
}

export function subscribeConditionalFormatPanelViewModel(listener: () => void): () => void {
  return subscribeCurrentSpreadsheetRuntimeInvalidation(listener);
}

export function createConditionalFormatPanelModel(): ConditionalFormatPanelModel {
  return {
    viewModel: createConditionalFormatPanelViewModel(),
  };
}
