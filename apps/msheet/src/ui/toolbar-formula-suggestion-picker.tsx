import type {SpreadsheetCommandRegistryItem} from "./use-spreadsheet-command-registry";
import {useUiStrings} from "./ui-i18n";
import {FormulaSuggestionPicker as Picker} from "./formula-suggestion-picker";

export function FormulaSuggestionPicker({commands}: {commands: readonly SpreadsheetCommandRegistryItem[]}) {
  const {displayLanguage} = useUiStrings();
  return <Picker commands={commands.map(command => ({...command, command: command.run}))}
    displayLanguage={displayLanguage} onCommand={run => run()} />;
}
