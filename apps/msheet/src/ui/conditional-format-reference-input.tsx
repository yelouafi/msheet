import type { HTMLInputTypeAttribute, InputHTMLAttributes } from "react";
import type { ConditionalFormatReferenceTarget } from "./conditional-format-reference-target";
import { ConditionalFormatValidationError } from "./conditional-format-validation-error";
import { ReferenceField } from "./controls/ReferenceField";
import { useReferencePickField } from "./controls/use-reference-pick-field";
import { useUiStrings } from "./kit/ui-language";
import type { ConditionalFormatReferenceEditing } from "./use-conditional-format-reference-editing";

interface ConditionalFormatReferenceInputProps {
  ariaLabel: string;
  editing: ConditionalFormatReferenceEditing;
  target: ConditionalFormatReferenceTarget;
  value: string;
  onValueChange: (value: string) => void;
  className?: string;
  errorId?: string;
  errorMessage?: string;
  disabled?: boolean;
  inputMode?: InputHTMLAttributes<HTMLInputElement>["inputMode"];
  invalid?: boolean;
  label?: string;
  monospace?: boolean;
  placeholder?: string;
  size?: "xs" | "sm";
  testId?: string;
  pickTestId?: string;
  type?: HTMLInputTypeAttribute;
}

/** A rule-form reference field (docs/ui-shell.md, "ReferenceField"): typed, or picked from the grid with the pick button
 * (Enter commits, Escape cancels; both restore the selection the pick began from). */
export function ConditionalFormatReferenceInput({
  ariaLabel,
  editing,
  target,
  value,
  onValueChange,
  className,
  errorId,
  errorMessage,
  disabled = false,
  inputMode,
  invalid = false,
  label,
  monospace = false,
  placeholder,
  size = "sm",
  testId = `conditional-format-${target}-reference`,
  pickTestId = `${testId}-pick`,
  type = "text",
}: ConditionalFormatReferenceInputProps) {
  const { t } = useUiStrings();
  const pick = useReferencePickField(editing.pickOptions(target));
  return (
    <div className={`min-w-0 ${className ?? ""}`.trim()}>
      <ReferenceField
        pick={pick}
        type={type}
        inputMode={inputMode}
        disabled={disabled}
        ariaLabel={ariaLabel}
        ariaDescribedBy={invalid && errorId ? errorId : undefined}
        label={label}
        doneLabel={t(target === "applyRange" ? "conditionalFormat.donePickingRange" : "conditionalFormat.donePickingReference")}
        pickLabel={t(target === "applyRange" ? "conditionalFormat.pickRange" : "conditionalFormat.pickFormulaReference")}
        inputTestId={testId}
        pickTestId={pickTestId}
        errorTestId={`${testId}-error`}
        invalid={invalid}
        monospace={monospace || value.trimStart().startsWith("=")}
        placeholder={placeholder}
        size={size}
        spellCheck={false}
        value={value}
        onFocus={() => editing.focusReferenceTarget(target)}
        onValueChange={(nextValue) => onValueChange(nextValue)}
      />
      {errorId && errorMessage && !pick.error ? (
        <ConditionalFormatValidationError id={errorId} invalid={invalid} message={errorMessage} />
      ) : null}
    </div>
  );
}
