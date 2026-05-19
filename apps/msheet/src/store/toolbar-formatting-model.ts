import type {
  BorderLineStyle,
  CellData,
  CellFormat,
  CellWrapStyle,
  SpreadsheetToolbarBorderCommand,
  SpreadsheetToolbarDisplayFormatShortcut,
  SpreadsheetToolbarFormattingCommand,
  SpreadsheetToolbarHorizontalAlignOption,
  SpreadsheetToolbarTextStyleOption,
  SpreadsheetToolbarVerticalAlignOption,
  SpreadsheetToolbarWrapStyleOption,
} from "@msheet/session";
import {
  session,
  subscribeCurrentSpreadsheetRuntimeInvalidation,
  type SpreadsheetSettings,
} from "./spreadsheet-runtime";
import { rememberCustomColor } from "./custom-color-model";

export interface ToolbarFormattingViewModel {
  activeCellData: CellData | undefined;
  activeCellFormat: CellFormat | undefined;
  activeCellLabel: string;
  currencySymbol: SpreadsheetSettings["currencySymbol"];
  customColors: string[];
  currentDisplayFormat: string | undefined;
  currentFontFamily: string | undefined;
  currentFontSize: number;
  currentWrapStyle: CellWrapStyle;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: SpreadsheetSettings["decimalSeparator"];
  displayFormatShortcuts: readonly SpreadsheetToolbarDisplayFormatShortcut[];
  functionLanguage: SpreadsheetSettings["functionLanguage"];
  horizontalAligns: readonly SpreadsheetToolbarHorizontalAlignOption[];
  locale: SpreadsheetSettings["locale"];
  resolvedCurrencySymbol: string;
  textStyles: readonly SpreadsheetToolbarTextStyleOption[];
  thousandsSeparator: SpreadsheetSettings["thousandsSeparator"];
  verticalAligns: readonly SpreadsheetToolbarVerticalAlignOption[];
  wrapStyles: readonly SpreadsheetToolbarWrapStyleOption[];
}

export interface ToolbarBorderViewModel {
  hasSelectionBorders: boolean;
  nextBorderColor: string;
  nextBorderLineStyle: BorderLineStyle;
  nextBorderWidth: number;
}

export interface ToolbarFormattingActions {
  dispatchCommand: (command: SpreadsheetToolbarFormattingCommand) => boolean;
  rememberCustomColor: (color: string) => void;
}

export interface ToolbarBorderActions {
  dispatchCommand: (command: SpreadsheetToolbarBorderCommand) => boolean;
}

export interface ToolbarFormattingModel {
  actions: {
    border: ToolbarBorderActions;
    formatting: ToolbarFormattingActions;
  };
  viewModel: {
    border: ToolbarBorderViewModel;
    formatting: ToolbarFormattingViewModel;
  };
}

export function dispatchToolbarFormattingCommand(
  command: SpreadsheetToolbarFormattingCommand,
): boolean {
  return session.dispatchToolbarFormattingCommand(command);
}

export function dispatchToolbarBorderCommand(
  command: SpreadsheetToolbarBorderCommand,
): boolean {
  return session.dispatchToolbarBorderCommand(command);
}

export function createToolbarFormattingViewModel(): ToolbarFormattingModel["viewModel"] {
  return session.getToolbarFormattingViewModel();
}

export function subscribeToolbarFormattingViewModel(listener: () => void): () => void {
  return subscribeCurrentSpreadsheetRuntimeInvalidation(listener);
}

export const toolbarFormattingActions: ToolbarFormattingModel["actions"] = {
  border: {
    dispatchCommand: dispatchToolbarBorderCommand,
  },
  formatting: {
    dispatchCommand: dispatchToolbarFormattingCommand,
    rememberCustomColor,
  },
};

export function createToolbarFormattingModel(): ToolbarFormattingModel {
  return {
    actions: toolbarFormattingActions,
    viewModel: createToolbarFormattingViewModel(),
  };
}
