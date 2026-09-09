import {createContext, useContext, type ReactNode} from "react";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
export type {UiMessageKey} from "./ui-messages";

const ConditionalFormatLanguage = createContext<DisplayLanguageSetting>("");
/** App-only presentation context for the nested rule editors. */
export function ConditionalFormatLanguageProvider({displayLanguage = "", children}: {
  displayLanguage?: DisplayLanguageSetting; children: ReactNode;
}) {
  return <ConditionalFormatLanguage value={displayLanguage}>{children}</ConditionalFormatLanguage>;
}
export function useConditionalFormatUiStrings() {
  return getUiStrings(useContext(ConditionalFormatLanguage));
}
