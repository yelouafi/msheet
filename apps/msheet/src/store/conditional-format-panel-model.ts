import type { ConditionalFormatRule } from "@msheet/session";
import {
  engine,
  session,
  type SpreadsheetSettings,
} from "./spreadsheet-runtime";

const EMPTY_RULES: ConditionalFormatRule[] = [];

export interface ConditionalFormatPanelFormatSettings {
  currencySymbol: SpreadsheetSettings["currencySymbol"];
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: SpreadsheetSettings["decimalSeparator"];
  functionLanguage: SpreadsheetSettings["functionLanguage"];
  locale: SpreadsheetSettings["locale"];
  thousandsSeparator: SpreadsheetSettings["thousandsSeparator"];
}

export interface ConditionalFormatPanelViewModel {
  allRules: ConditionalFormatRule[];
  customColors: string[];
  formatSettings: ConditionalFormatPanelFormatSettings;
  rangeSeparator: string;
}

export interface ConditionalFormatPanelModel {
  viewModel: ConditionalFormatPanelViewModel;
}

export function createConditionalFormatPanelViewModel(): ConditionalFormatPanelViewModel {
  const { activeSheetId } = session.getState();
  const activeSheet = session.getDocumentState().sheets[activeSheetId];
  const settings = engine.getSettings();

  return {
    allRules: activeSheet?.conditionalFormats ?? EMPTY_RULES,
    customColors: engine.getCustomColors(),
    formatSettings: {
      currencySymbol: settings.currencySymbol,
      dateOrderPreference: settings.dateOrderPreference,
      decimalSeparator: settings.decimalSeparator,
      functionLanguage: settings.functionLanguage,
      locale: settings.locale,
      thousandsSeparator: settings.thousandsSeparator,
    },
    rangeSeparator: session.getFormulaArgumentSeparator(),
  };
}

export function createConditionalFormatPanelModel(): ConditionalFormatPanelModel {
  return {
    viewModel: createConditionalFormatPanelViewModel(),
  };
}
