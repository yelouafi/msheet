import type {ReactNode} from "react";
import type {DisplayLanguageSetting} from "./display-language";
import {PanelHeader} from "./kit/PanelShell";
import {UiLanguageProvider} from "./kit/ui-language";

/**
 * The kit panel header for panels not yet built on PanelShell (slicer, PivotTable, conditional formatting), with
 * their explicit display language.
 */
export function InspectorPanelHeaderView({displayLanguage, ...props}: {
  displayLanguage?: DisplayLanguageSetting;
  actions?: ReactNode;
  onClose?: () => void;
  onCollapse: () => void;
  status?: ReactNode;
  subtitle?: ReactNode;
  title: ReactNode;
}) {
  const header = <PanelHeader {...props} />;
  return displayLanguage === undefined ? header : <UiLanguageProvider displayLanguage={displayLanguage}>{header}</UiLanguageProvider>;
}
