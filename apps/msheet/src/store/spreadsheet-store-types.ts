import type { SpreadsheetRuntimeOptions } from "./spreadsheet-runtime";
import type { DisplayLanguageSetting } from "../ui/display-language";

// Production host store. Spreadsheet behavior lives in session/runtime APIs.
export interface SpreadsheetStore {
  runtimeId: number;
  displayLanguage: DisplayLanguageSetting;
  showFormulaBar: boolean;
  showFormulas: boolean;
  showHeadings: boolean;
}

export type SpreadsheetStoreSnapshot = SpreadsheetStore;

export type SpreadsheetStoreRuntimeOptions = Partial<SpreadsheetRuntimeOptions> & {
  displayLanguage?: DisplayLanguageSetting;
  showFormulaBar?: boolean;
  showFormulas?: boolean;
  showHeadings?: boolean;
};
