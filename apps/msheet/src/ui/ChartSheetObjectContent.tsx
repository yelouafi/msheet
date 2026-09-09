import type {ComponentProps} from "react";
import {ChartSheetObjectContentView} from "./ChartSheetObjectContentView";
import {useUiStrings} from "./ui-i18n";
export {ChartRenderContent} from "./ChartSheetObjectContentView";
export function ChartSheetObjectContent(props: Omit<ComponentProps<typeof ChartSheetObjectContentView>, "displayLanguage">) {
  const {displayLanguage} = useUiStrings();
  return <ChartSheetObjectContentView {...props} displayLanguage={displayLanguage} />;
}
