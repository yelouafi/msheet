import type {
  FocusEvent,
  HTMLInputTypeAttribute,
  InputHTMLAttributes,
} from "react";
import type { ConditionalFormatReferenceTarget } from "./conditional-format-reference-target";
import { ConditionalFormatValidationError } from "./conditional-format-validation-error";

type ReferenceInputTarget = ConditionalFormatReferenceTarget;

export interface ConditionalFormatReferenceInputBridge {
  focusReferenceTarget: (
    target: ReferenceInputTarget,
    event: FocusEvent<HTMLInputElement>,
  ) => void;
  getReferenceInputClass: (
    target: ReferenceInputTarget,
    baseClassName: string,
    options?: { invalid?: boolean },
  ) => string;
  handleReferenceInputActivity: (
    target: ReferenceInputTarget,
  ) => (event: { currentTarget: HTMLInputElement }) => void;
  handleReferenceInputChange: (
    target: ReferenceInputTarget,
    setter: (value: string) => void,
  ) => (event: { currentTarget: HTMLInputElement }) => void;
  registerReferenceInput: (
    target: ReferenceInputTarget,
  ) => (node: HTMLInputElement | null) => void;
}

interface ConditionalFormatReferenceInputProps {
  ariaLabel: string;
  baseClassName: string;
  bridge: ConditionalFormatReferenceInputBridge;
  target: ReferenceInputTarget;
  value: string;
  onValueChange: (value: string) => void;
  errorId?: string;
  errorMessage?: string;
  disabled?: boolean;
  inputMode?: InputHTMLAttributes<HTMLInputElement>["inputMode"];
  invalid?: boolean;
  label?: string;
  type?: HTMLInputTypeAttribute;
}

export function ConditionalFormatReferenceInput({
  ariaLabel,
  baseClassName,
  bridge,
  target,
  value,
  onValueChange,
  errorId,
  errorMessage,
  disabled = false,
  inputMode,
  invalid = false,
  label,
  type = "text",
}: ConditionalFormatReferenceInputProps) {
  const input = (
    <>
      <input
        type={type}
        inputMode={inputMode}
        disabled={disabled}
        ref={bridge.registerReferenceInput(target)}
        className={bridge.getReferenceInputClass(
          target,
          baseClassName,
          { invalid },
        )}
        value={value}
        onFocus={(event) => bridge.focusReferenceTarget(target, event)}
        onSelect={bridge.handleReferenceInputActivity(target)}
        onKeyUp={bridge.handleReferenceInputActivity(target)}
        onMouseUp={bridge.handleReferenceInputActivity(target)}
        onChange={bridge.handleReferenceInputChange(target, onValueChange)}
        aria-label={ariaLabel}
        aria-invalid={invalid}
        aria-describedby={invalid ? errorId : undefined}
      />
      {errorId && errorMessage ? (
        <ConditionalFormatValidationError
          id={errorId}
          invalid={invalid}
          message={errorMessage}
        />
      ) : null}
    </>
  );

  if (!label) return input;

  return (
    <label className="block">
      <span className="mb-1 block text-[13px] font-medium text-gray-700">
        {label}
      </span>
      {input}
    </label>
  );
}
