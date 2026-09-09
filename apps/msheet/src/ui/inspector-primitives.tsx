import type {ComponentProps} from "react";
import {InspectorPanelHeaderView} from "./InspectorPrimitivesView";
import {useUiStrings} from "./ui-i18n";
export {InspectorTabs, InspectorSection} from "./InspectorPrimitivesView";
export function InspectorPanelHeader(props: ComponentProps<typeof InspectorPanelHeaderView>) {
  const {displayLanguage} = useUiStrings();
  return <InspectorPanelHeaderView {...props} displayLanguage={props.displayLanguage ?? displayLanguage} />;
}
