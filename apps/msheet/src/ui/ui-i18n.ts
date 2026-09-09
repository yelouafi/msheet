import {useSpreadsheetStore} from "../store/spreadsheet-store";
import {getUiStrings} from "./ui-messages";
export {getUiMessage, getResolvedUiLanguageName, getResolvedUiLanguageLabel, type UiMessageKey} from "./ui-messages";

/** Legacy shell subscription. Shared presentation uses explicit language inputs. */
export function useUiStrings() {
  return getUiStrings(useSpreadsheetStore(state => state.displayLanguage));
}
