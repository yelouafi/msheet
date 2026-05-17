import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { setSettings } from "../store/toolbar-settings-model";
import type { SpreadsheetSettings } from "./spreadsheet-ui-session";

type SpreadsheetStoreState = ReturnType<typeof useSpreadsheetStore.getState>;

export interface ToolbarSettingsStoreBridge {
  displayLanguage: SpreadsheetStoreState["displayLanguage"];
  setDisplayLanguage: SpreadsheetStoreState["setDisplayLanguage"];
  setSettings: (settings: Partial<SpreadsheetSettings>) => void;
  settings: SpreadsheetSettings;
}

export function useToolbarSettingsStoreBridge(): ToolbarSettingsStoreBridge {
  const dateOrderPreference = useSpreadsheetStore((state) => state.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((state) => state.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((state) => state.thousandsSeparator);
  const currencySymbol = useSpreadsheetStore((state) => state.currencySymbol);
  const locale = useSpreadsheetStore((state) => state.locale);
  const functionLanguage = useSpreadsheetStore((state) => state.functionLanguage);
  const displayLanguage = useSpreadsheetStore((state) => state.displayLanguage);
  const setDisplayLanguage = useSpreadsheetStore((state) => state.setDisplayLanguage);

  return {
    displayLanguage,
    setDisplayLanguage,
    setSettings,
    settings: {
      currencySymbol,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    },
  };
}
