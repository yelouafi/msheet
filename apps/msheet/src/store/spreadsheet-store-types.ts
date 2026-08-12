import type { SpreadsheetRuntimeOptions } from "./spreadsheet-runtime";
import type { DisplayLanguageSetting } from "../ui/display-language";
import type { WorksheetViewMode } from "../ui/worksheet-view-mode-model";

// Production host store. Spreadsheet behavior lives in session/runtime APIs.
export interface SpreadsheetStore {
  runtimeId: number;
  displayLanguage: DisplayLanguageSetting;
  showFormulaBar: boolean;
  showFormulas: boolean;
  showHeadings: boolean;
  worksheetViewMode: WorksheetViewMode;
}

export type SpreadsheetStoreSnapshot = SpreadsheetStore;

export type SpreadsheetStoreRuntimeOptions = Partial<SpreadsheetRuntimeOptions> & {
  displayLanguage?: DisplayLanguageSetting;
  showFormulaBar?: boolean;
  showFormulas?: boolean;
  showHeadings?: boolean;
  worksheetViewMode?: WorksheetViewMode;
};
