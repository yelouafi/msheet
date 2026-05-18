import type {
  BorderLineStyle,
  BorderPreset,
  CellData,
  CellFormat,
  CellWrapStyle,
} from "@msheet/session";
import {
  DEFAULT_CELL_FONT_SIZE,
} from "@msheet/session";
import {
  engine,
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
  const runtime = session.getState();
  const settings = engine.getSettings();
  const activeCellData = session.getActiveCellData();
  const activeCellFormat = activeCellData?.format;

  return {
    border: {
      hasSelectionBorders: session.hasBorderInSelection(),
      nextBorderColor: runtime.nextBorderColor,
      nextBorderLineStyle: runtime.nextBorderLineStyle,
      nextBorderWidth: runtime.nextBorderWidth,
    },
    formatting: {
      activeCellData,
      activeCellFormat,
      activeCellLabel: session.getActiveCellLabel(),
      currencySymbol: settings.currencySymbol,
      customColors: engine.getCustomColors(),
      currentDisplayFormat: activeCellFormat?.displayFormat,
      currentFontFamily: activeCellFormat?.fontFamily,
      currentFontSize: activeCellFormat?.fontSize ?? DEFAULT_CELL_FONT_SIZE,
      currentWrapStyle: activeCellFormat?.wrapStyle ?? "overflow",
      dateOrderPreference: settings.dateOrderPreference,
      decimalSeparator: settings.decimalSeparator,
      functionLanguage: settings.functionLanguage,
      locale: settings.locale,
      thousandsSeparator: settings.thousandsSeparator,
    },
  };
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
