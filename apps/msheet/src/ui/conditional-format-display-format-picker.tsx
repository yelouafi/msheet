import {
  DisplayFormatPicker,
  type DisplayFormatPickerProps,
} from "./display-format-picker";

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
  return (
    <DisplayFormatPicker
      {...props}
      testId="conditional-format-display-format-button"
    />
  );
}
