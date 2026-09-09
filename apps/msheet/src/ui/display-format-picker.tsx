import {DisplayFormatPickerView, type DisplayFormatPickerProps} from "./DisplayFormatPickerView";
import {useUiStrings} from "./ui-i18n";
export type {DisplayFormatPickerProps} from "./DisplayFormatPickerView";
export function DisplayFormatPicker(props: DisplayFormatPickerProps) {
  const {displayLanguage} = useUiStrings();
  return <DisplayFormatPickerView {...props} displayLanguage={props.displayLanguage ?? displayLanguage} />;
}
