import {createContext, useContext, type ReactNode} from "react";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
export type {UiMessageKey} from "./ui-messages";

const ChartEditorLanguage = createContext<DisplayLanguageSetting>("");
/** App-only presentation context for the nested chart editors. */
export function ChartEditorLanguageProvider({displayLanguage = "", children}: {
  displayLanguage?: DisplayLanguageSetting; children: ReactNode;
}) {
  return <ChartEditorLanguage value={displayLanguage}>{children}</ChartEditorLanguage>;
}
export function useChartEditorUiStrings() {
  return getUiStrings(useContext(ChartEditorLanguage));
}
