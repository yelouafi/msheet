import {
  forwardRef,
  type InputHTMLAttributes,
} from "react";
import { ReferenceField } from "./controls/ReferenceField";
import type { ReferencePickField } from "./controls/use-reference-pick-field";

interface DataValidationFormulaEntryProps {
  /** The field's grid pick (formula mode: the reference is inserted at the caret). */
  pick: ReferencePickField;
  cancelLabel: string;
  id: string;
  label: string;
  value: string;
  onValueChange: (value: string) => void;
  pickLabel: string;
  testId: string;
  invalid?: boolean;
  formulaOnly?: boolean;
  placeholder?: string;
  inputMode?: InputHTMLAttributes<HTMLInputElement>["inputMode"];
}

export const DataValidationFormulaEntry = forwardRef<
  HTMLInputElement,
  DataValidationFormulaEntryProps
>(function DataValidationFormulaEntry({
  pick,
  cancelLabel,
  id,
  label,
  value,
  onValueChange,
  pickLabel,
  testId,
  invalid = false,
  formulaOnly = false,
  placeholder,
  inputMode = "text",
}, ref) {
  return (
    <ReferenceField
      pick={pick}
      inputRef={ref}
      autoCapitalize="off"
      autoCorrect="off"
      cancelLabel={cancelLabel}
      dataFormulaOnly={formulaOnly}
      doneLabel={pickLabel}
      id={id}
      inputMode={inputMode}
      inputTestId={testId}
      invalid={invalid}
      label={label}
      monospace={formulaOnly || value.trimStart().startsWith("=")}
      pickLabel={pickLabel}
      pickTestId={`${testId}-pick`}
      placeholder={placeholder}
      // The collapsed dialog's strip is for picking; typing resumes once the pick ends.
      readOnly={pick.picking}
      size="md"
      spellCheck={false}
      value={value}
      onValueChange={(nextValue) => onValueChange(nextValue)}
    />
  );
});
