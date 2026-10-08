import {
  forwardRef,
  type InputHTMLAttributes,
} from "react";
import { ReferenceSelector } from "./ReferenceSelector";

interface DataValidationFormulaEntryProps {
  cancelLabel: string;
  id: string;
  label: string;
  value: string;
  onValueChange: (value: string) => void;
  onSelectionActivity: (input: HTMLInputElement) => void;
  onCancelPicking: () => void;
  onTogglePicking: () => void;
  pickLabel: string;
  testId: string;
  invalid?: boolean;
  formulaOnly?: boolean;
  picking?: boolean;
  placeholder?: string;
  inputMode?: InputHTMLAttributes<HTMLInputElement>["inputMode"];
}

export const DataValidationFormulaEntry = forwardRef<
  HTMLInputElement,
  DataValidationFormulaEntryProps
>(function DataValidationFormulaEntry({
  cancelLabel,
  id,
  label,
  value,
  onValueChange,
  onSelectionActivity,
  onCancelPicking,
  onTogglePicking,
  pickLabel,
  testId,
  invalid = false,
  formulaOnly = false,
  picking = false,
  placeholder,
  inputMode = "text",
}, ref) {
  return (
    <ReferenceSelector
      ref={ref}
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
      picking={picking}
      placeholder={placeholder}
      size="md"
      spellCheck={false}
      tone="green"
      value={value}
      onCancelPicking={onCancelPicking}
      onKeyUp={(event) => onSelectionActivity(event.currentTarget)}
      onMouseUp={(event) => onSelectionActivity(event.currentTarget)}
      onPick={onTogglePicking}
      onSelect={(event) => onSelectionActivity(event.currentTarget)}
      onValueChange={(nextValue, input) => {
        onValueChange(nextValue);
        onSelectionActivity(input);
      }}
    />
  );
});
