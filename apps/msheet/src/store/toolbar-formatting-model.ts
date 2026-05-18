import type {
  BorderLineStyle,
  BorderPreset,
  CellData,
  CellFormat,
  CellWrapStyle,
} from "@msheet/session";
import {
  session,
  type SpreadsheetSettings,
} from "./spreadsheet-runtime";
import { rememberCustomColor } from "./custom-color-model";
import {
  applyBorderPreset,
  setNextBorderColor,
  setNextBorderLineStyle,
  setNextBorderWidth,
} from "./toolbar-border-model";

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
  functionLanguage: SpreadsheetSettings["functionLanguage"];
  locale: SpreadsheetSettings["locale"];
  thousandsSeparator: SpreadsheetSettings["thousandsSeparator"];
}

export interface ToolbarBorderViewModel {
  hasSelectionBorders: boolean;
  nextBorderColor: string;
  nextBorderLineStyle: BorderLineStyle;
  nextBorderWidth: number;
}

export interface ToolbarFormattingActions {
  formatSelectedCells: (format: Partial<CellFormat>) => void;
  rememberCustomColor: (color: string) => void;
}

export interface ToolbarBorderActions {
  applyBorderPreset: (preset: BorderPreset) => void;
  setNextBorderColor: (color: string) => void;
  setNextBorderLineStyle: (lineStyle: BorderLineStyle) => void;
  setNextBorderWidth: (width: number) => void;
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

export function formatSelectedCells(format: Partial<CellFormat>): void {
  session.formatSelectedCells(format);
  session.dismissClipboardOverlay();
}

export function createToolbarFormattingViewModel(): ToolbarFormattingModel["viewModel"] {
  return session.getToolbarFormattingViewModel();
}

export const toolbarFormattingActions: ToolbarFormattingModel["actions"] = {
  border: {
    applyBorderPreset,
    setNextBorderColor,
    setNextBorderLineStyle,
    setNextBorderWidth,
  },
  formatting: {
    formatSelectedCells,
    rememberCustomColor,
  },
};

export function createToolbarFormattingModel(): ToolbarFormattingModel {
  return {
    actions: toolbarFormattingActions,
    viewModel: createToolbarFormattingViewModel(),
  };
}
