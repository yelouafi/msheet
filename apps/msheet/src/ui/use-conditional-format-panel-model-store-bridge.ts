import {
  createConditionalFormatPanelModel,
  type ConditionalFormatPanelModel,
} from "../store/conditional-format-panel-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export type ConditionalFormatPanelModelStoreBridge = ConditionalFormatPanelModel;

export function useConditionalFormatPanelModelStoreBridge(): ConditionalFormatPanelModelStoreBridge {
  useSpreadsheetStore((state) => state.activeSheetId);
  useSpreadsheetStore((state) => state.sheets[state.activeSheetId]?.conditionalFormats);
  useSpreadsheetStore((state) => state.customColors.join("\0"));
  useSpreadsheetStore((state) => state.currencySymbol);
  useSpreadsheetStore((state) => state.dateOrderPreference);
  useSpreadsheetStore((state) => state.decimalSeparator);
  useSpreadsheetStore((state) => state.functionLanguage);
  useSpreadsheetStore((state) => state.locale);
  useSpreadsheetStore((state) => state.thousandsSeparator);

  return createConditionalFormatPanelModel();
}
