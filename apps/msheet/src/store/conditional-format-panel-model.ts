import type {
  SpreadsheetConditionalFormatPanelFormatSettings as ConditionalFormatPanelFormatSettings,
  SpreadsheetConditionalFormatPanelViewModel as ConditionalFormatPanelViewModel,
} from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export type { ConditionalFormatPanelFormatSettings, ConditionalFormatPanelViewModel };

export interface ConditionalFormatPanelModel {
  viewModel: ConditionalFormatPanelViewModel;
}

export function createConditionalFormatPanelViewModel(): ConditionalFormatPanelViewModel {
  return session.getConditionalFormatPanelViewModel();
}

export function createConditionalFormatPanelModel(): ConditionalFormatPanelModel {
  return {
    viewModel: createConditionalFormatPanelViewModel(),
  };
}
