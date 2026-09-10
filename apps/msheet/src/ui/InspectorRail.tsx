import type {ComponentProps} from "react";
import {useUiStrings} from "./ui-i18n";
import {InspectorRailView} from "./InspectorRailView";
export function InspectorRail(props: Omit<ComponentProps<typeof InspectorRailView>, "displayLanguage">) {
  const {displayLanguage} = useUiStrings();
  return <InspectorRailView {...props} displayLanguage={displayLanguage} />;
}
