import { useMemo } from "react";
import { getConditionalFormatFormulaArgumentSeparator } from "../store/conditional-format-helpers";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { EMPTY_RULES } from "./conditional-format-rule-ranges";

export function useConditionalFormatPanelModelStoreBridge() {
  const locale = useSpreadsheetStore((state) => state.locale);
  const functionLanguage = useSpreadsheetStore((state) => state.functionLanguage);
  const dateOrderPreference = useSpreadsheetStore((state) => state.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((state) => state.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((state) => state.thousandsSeparator);
  const currencySymbol = useSpreadsheetStore((state) => state.currencySymbol);
  const allRules = useSpreadsheetStore(
    (state) => state.sheets[state.activeSheetId]?.conditionalFormats ?? EMPTY_RULES,
  );
  const customColorsKey = useSpreadsheetStore((state) => state.customColors.join("\0"));
  const customColors = useMemo(
    () => (customColorsKey === "" ? [] : customColorsKey.split("\0")),
    [customColorsKey],
  );
  const rangeSeparator = getConditionalFormatFormulaArgumentSeparator();

  return {
    allRules,
    customColors,
    formatSettings: {
      currencySymbol,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    },
    rangeSeparator,
  };
}
