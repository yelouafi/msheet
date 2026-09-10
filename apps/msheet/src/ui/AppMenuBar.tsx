import {AppMenuBarContent, type AppMenuCommand} from "./AppMenuBarContent";
import {useUiStrings} from "./ui-i18n";

export function AppMenuBar({commands}: {commands: readonly AppMenuCommand[]}) {
  const {t} = useUiStrings();
  return <AppMenuBarContent commands={commands} t={t} />;
}
