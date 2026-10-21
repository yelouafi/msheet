import {createContext, useContext, type ReactNode} from "react";
import type {DisplayLanguageSetting} from "../display-language";
import {getUiStrings} from "../ui-messages";

const UiLanguage = createContext<DisplayLanguageSetting>("");

/** The one app-wide presentation-language context (docs/ui-shell.md). `displayLanguage` is an app preference. */
export function UiLanguageProvider({displayLanguage = "", children}: {
  displayLanguage?: DisplayLanguageSetting; children: ReactNode;
}) {
  return <UiLanguage value={displayLanguage}>{children}</UiLanguage>;
}

/** UI strings for the nearest {@link UiLanguageProvider}; without one, the browser language. */
export function useUiStrings() {
  return getUiStrings(useContext(UiLanguage));
}
