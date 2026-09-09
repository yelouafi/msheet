import {useConditionalFormatUiStrings} from "./conditional-format-ui-language";
import {
  DisplayFormatPickerView,
  type DisplayFormatPickerProps,
} from "./DisplayFormatPickerView";

export function ConditionalDisplayFormatPicker(
  props: Omit<
    DisplayFormatPickerProps,
    | "allowedOptionIds"
    | "buttonClassName"
    | "includeCustom"
    | "onCustomFormat"
    | "rootClassName"
    | "testId"
  >,
) {
  const {displayLanguage} = useConditionalFormatUiStrings();
  return (
    <DisplayFormatPickerView displayLanguage={displayLanguage}
      {...props}
      testId="conditional-format-display-format-button"
    />
  );
}
